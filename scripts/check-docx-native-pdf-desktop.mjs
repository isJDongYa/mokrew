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
import {chmodSync,copyFileSync,mkdtempSync,readdirSync,readFileSync,statSync,writeFileSync} from 'node:fs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {unzipSync} from 'fflate';
import {getDocument,OPS} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx','docx-02-mixed-sections.docx',
  'docx-26-tide-gate-revision-batches.docx','docx-27-spillway-relay-comment-threads.docx','docx-51-heading-contents.docx',
  'docx-52-caption-note-register.docx','docx-11-section-caret.docx','docx-24-gantry-clearance-anchors.docx'];
const [book,mixed,revisions,comments,toc,notes,external,alpha]=fixtures;
const q=JSON.stringify;
const sha=v=>createHash('sha256').update(v).digest('hex');
const clean=s=>s.normalize('NFKC').replace(/[\s\u200b-\u200f\u202a-\u202e]/gu,'');
const dlg='dialog.word-print-preview[data-word-pdf-export][open]';
const output=dlg+' [data-word-print-export-pdf]';
const sheets=dlg+' .word-print-sheets .word-print-paper';
const ribbon='.document-ribbon:not([hidden]) ';
const body='.document-body .office-page[data-document-page]';
const btn=s=>'button[aria-label='+q(s)+']';
const field=s=>dlg+' [aria-label='+q(s)+']';
const tab=s=>ribbon+' [data-office-tab='+q(s)+']';
const scope=dlg+' [data-word-print-scope]';
const selector=p=>body+' p[data-paragraph='+q(p.id)+']';
const state=dlg+' [data-word-pdf-state]';
const printed=()=>[...document.querySelectorAll('.word-print-sheets .word-print-paper')].map(el=>{
  const measure=n=>{
    const b=el.getBoundingClientRect(),r=n.getBoundingClientRect();
    return [(r.left-b.left)/b.width,(r.top-b.top)/b.height,r.width/b.width,r.height/b.height];
  };
  return {index:+el.dataset.wordPrintPage,label:el.dataset.wordPrintLabel,size:[parseFloat(el.style.inlineSize),parseFloat(el.style.blockSize)],
    lines:[...el.querySelectorAll('p[data-paragraph]')].map(p=>p.textContent).filter(Boolean),
    headings:[...el.querySelectorAll('p[data-word-outline-level]')].map(p=>[p.textContent,p.dataset.wordOutlineLevel,measure(p)[1]]),
    header:el.querySelector('header')?.innerText??'',footer:el.querySelector('footer')?.innerText??'',
    links:[...el.querySelectorAll('a[href]')].map(a=>[a.textContent,a.getAttribute('href')]),
    table:[...el.querySelectorAll('table')].map(measure),
    notes:[...el.querySelectorAll('[data-word-note]')].map(n=>n.textContent),
    pictures:[...el.querySelectorAll('img')].filter(n=>!n.hidden&&n.offsetWidth>1).map(n=>[n.naturalWidth,n.naturalHeight,...measure(n)]),
    dirty:!!el.querySelector('[contenteditable=true],[data-selected],[data-word-format-mark],.word-picture-handles,.word-layout-handle'),
  };
});
// Suppress the real download picker and capture the exact output bytes in this hidden window only.
function listen(){
  const make=URL.createObjectURL,click=HTMLAnchorElement.prototype.click,urls=new Map();
  window.npDownloads=[];
  URL.createObjectURL=function(blob){
    const id=make.call(this,blob);if(blob.type==='application/pdf')urls.set(id,blob);return id;
  };
  HTMLAnchorElement.prototype.click=function(){
    const blob=urls.get(this.href);
    if(!blob||!this.download)return click.call(this);
    urls.delete(this.href);
    if(window.npFailure){window.npFailure=false;throw Error('Local output failed')}
    const entry={name:this.download};window.npDownloads.push(entry);const reader=new FileReader();
    reader.onload=()=>{entry.base64=reader.result.split(',')[1]};reader.readAsDataURL(blob);
  };
  window.npDone=()=>{URL.createObjectURL=make;HTMLAnchorElement.prototype.click=click;
    delete window.npDownloads;delete window.npDone;delete window.npFailure;return true};
  return true;
}
async function inspect(bytes,paper,id,save,all=false){
  const task=getDocument({data:new Uint8Array(bytes),isEvalSupported:false,verbosity:0});
  const detail=[];
  try{
    const pdf=await task.promise;assert.equal(pdf.numPages,paper.length);
    const labels=await pdf.getPageLabels(),meta=await pdf.getMetadata();
    for(let i=0;i<pdf.numPages;i++){
      const p=await pdf.getPage(i+1),v=p.getViewport({scale:1}),source=paper[i];
      const tokens=(await p.getTextContent()).items.filter(x=>x.str).map(x=>[x.str,x.transform[4],x.transform[5],x.fontName]);
      const text=tokens.map(t=>t[0]).join('');
      const links=[];
      for(const a of await p.getAnnotations()){
        const target=typeof a.dest==='string'?await pdf.getDestination(a.dest):a.dest;
        links.push({url:a.url,page:target?await pdf.getPageIndex(target[0])+1:null,rect:a.rect});
      }
      const size=[v.width,v.height];size.forEach((n,i)=>assert.ok(Math.abs(n-source.size[i]*.75)<=1));
      const label=labels?.[i]??String(i+1);assert.equal(label,source.label);
      const matches=source.lines.filter(s=>clean(s).length>3&&clean(text).includes(clean(s)));
      const ops=await p.getOperatorList();
      const images=ops.fnArray.flatMap((op,n)=>op===OPS.paintImageXObject?[ops.argsArray[n].slice(1)]:[]);
      const page={label,size,text,links,matches,images,fonts:[...new Set(tokens.map(t=>t[3]))],tokens};
      if(all||i===0||source.pictures.length||source.table.length){
        const viewport=p.getViewport({scale:1.2}),canvas=createCanvas(viewport.width,viewport.height),ctx=canvas.getContext('2d');
        await p.render({canvas,canvasContext:ctx,viewport}).promise;
        page.layers=[];
        for(const [i,op] of ops.fnArray.entries())if(op===OPS.paintImageXObject){
          const [name]=ops.argsArray[i];const image=(name.startsWith('g_')?p.commonObjs:p.objs).get(name);
          if(!image?.data||![2,3].includes(image.kind))continue;
          const rgba=image.kind===3?image.data:Buffer.alloc(image.width*image.height*4,255);
          if(image.kind===2)for(let j=0;j<image.width*image.height;j++)rgba.set(image.data.subarray(j*3,j*3+3),j*4);
          page.layers.push(layer(image.width,image.height,rgba));
        }
        const picture=canvas.toBuffer('image/png'),file=id+'-page-'+(i+1)+'.png';
        save(file,picture);
        const probe=([x,y,w,h])=>{
          const rect=ctx.getImageData(Math.floor(x*canvas.width),Math.floor(y*canvas.height),Math.max(1,Math.round(w*canvas.width)),Math.max(1,Math.round(h*canvas.height)));
          let ink=0;for(let i=0;i<rect.data.length;i+=4)if(rect.data[i+3]>0&&Math.min(...rect.data.slice(i,i+3))<215)ink++;
          return ink;
        };
        page.paint={file,sha:sha(picture),pictures:source.pictures.map(p=>probe(p.slice(2))),tables:source.table.map(probe)};
      }
      detail.push(page);p.cleanup();
    }
    const outlines=[];
    const outline=async(items,depth=1)=>{
      for(const item of items??[]){
        const dest=typeof item.dest==='string'?await pdf.getDestination(item.dest):item.dest;
        outlines.push({title:item.title,depth,page:dest?await pdf.getPageIndex(dest[0])+1:null,top:dest?.[3]});
        await outline(item.items,depth+1);
      }
    };
    await outline(await pdf.getOutline());
    return {labels,info:meta.info,pages:detail,outlines};
  }finally{await task.destroy()}
}
export async function run(c,key,file=book,projection){
  const d=await layoutRibbonScenario(c,key,file,projection);
  const path=join(c.project,file);
  let initial,before,original,pages;
  const save=(name,bytes)=>{if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,name),bytes)};
  const check=(fn,...args)=>c.evaluate('('+fn+')('+args.map(q).join(',')+')');
  const read=(s,k)=>check((s,k)=>document.querySelector(s)?.[k],s,k);
  const has=s=>check(s=>!!document.querySelector(s),s);
  const shot=t=>c.shot(key+'-'+t);
  const change=async(s,value,kind='change')=>{
    await d.observe(s);
    await check((s,value,kind)=>{const e=document.querySelector(s);e.value=String(value);e.dispatchEvent(new Event(kind,{bubbles:true}))},s,value,kind);
    await d.idle();
  };
  await check(listen);
  const jobs=()=>check(()=>window.npDownloads.map(o=>o.name));
  const ready=async()=>{await d.observe(output+':enabled');await d.idle()};
  const open=async(entry='quick',tag=entry)=>{
    initial=await d.status();before=await c.activeDocument();original=sha(readFileSync(path));pages=await d.pageState();
    if(entry==='file'){
      await d.click(ribbon+'.office-file-menu');await d.observe('.word-file-menu '+btn('导出 PDF'));
      const name=await read('.word-file-menu '+btn('导出 PDF'),'textContent');assert.ok(name.includes('输出为 PDF'));
      await shot(tag+'-menu');await d.click('.word-file-menu '+btn('导出 PDF'));
    }else if(entry==='tools'){await d.tab('tools');await d.button('输出为 PDF')}
    else if(entry==='more')await d.action('tools','输出工具','输出为 PDF',tag+'-menu');
    else{
      const quick=ribbon+btn('导出 PDF');await d.observe(quick);
      const label=await check(s=>document.querySelector(s).dataset.hint,quick);d.note('shortcut',{label});
      assert.equal(label,'输出为 PDF');await d.click(quick);
    }
    await ready();await shot(tag+'-open');
    const opening=await check(s=>{const root=document.querySelector(s);return {name:root.querySelector('.word-pdf-source').textContent,
      title:root.ariaLabel,quality:root.querySelector('[aria-label="图片质量"]').value,from:root.querySelector('[data-word-pdf-from]').value,
      to:root.querySelector('[data-word-pdf-to]').value,normal:root.querySelector('[aria-label="普通 PDF"]').checked,
      count:root.querySelectorAll('.word-print-sheets .word-print-paper').length,items:[...root.querySelector('[data-word-print-scope]').options].map(n=>[n.value,n.disabled])}},dlg);
    d.note(tag+'-open',{opening});assert.equal(opening.name,file);assert.ok(opening.normal);
    assert.equal(opening.quality,'standard');assert.equal(opening.count,pages.length);return opening;
  };
  const end=async()=>{
    await d.click(dlg+' '+btn('关闭'));await c.until(async()=>!await has(dlg),'close PDF panel');
    const now=await d.status();assert.equal(await c.activeDocument(),before);
    assert.equal(now.revision,initial.revision);assert.equal(now.dirty,initial.dirty);assert.equal(sha(readFileSync(path)),original);
    d.note('returned',{sameDocument:true,revision:now.revision,intact:original});await d.idle();
  };
  const bounds=async(from,to,good=true)=>{
    for(const [k,val] of [['from',from],['to',to]])await change(dlg+' [data-word-pdf-'+k+']',val,'input');
    if(good)await ready();else await d.observe(output+':disabled');
    const paper=await check(printed);
    const indexes=paper.map(p=>p.index),error=await read(dlg+' .word-pdf-error','textContent');
    d.note('interval',{from,to,good,indexes,error});
    if(good)assert.deepEqual(indexes,Array.from({length:to-from+1},(_,i)=>from+i));else assert.ok(error&&indexes.length===0);
    return paper;
  };
  const exportAs=async(id,trigger=output,all=false)=>{
    await ready();const paper=await check(printed),n=(await jobs()).length;
    assert.ok(paper.length>0&&paper.every(p=>!p.dirty));
    await shot(id+'-preview');await d.click(trigger);
    await c.until(()=>check(i=>!!window.npDownloads[i]?.base64,n),'real PDF file bytes '+id);
    const name=await check(i=>window.npDownloads[i].name,n);
    const bytes=Buffer.from(await check(i=>window.npDownloads[i].base64,n),'base64');
    assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
    const path=join(c.project,name);writeFileSync(path,bytes);const saved=readFileSync(path);
    const target=key+'-'+id+'.pdf';save(target,saved);
    const result=await inspect(saved,paper,key+'-'+id,save,all);
    d.note(id+'-pdf',{name,output:target,sha:sha(saved),size:saved.length,paper,...result});await shot(id+'-result');
    return {...result,paper,name,bytes:saved};
  };
  const finish=async(...ids)=>{await end();await check(()=>window.npDone());d.finish(...ids)};
  return {...d,open,end,check,jobs,ready,change,read,has,shot,exportAs,bounds,finish,done:d.finish};
}


export function verifyBook(result,indexes){
  const titles=['北湾观测站运行手册','设备交接','数据核对','巡检路线','异常复核','结案归档'];
  assert.deepEqual(result.paper.map(s=>s.index),indexes);
  for(const [i,p] of result.pages.entries()){
    const raw=result.paper[i],t=clean(p.text);
    const original=titles[raw.index-1];
    assert.ok(t.includes(original),raw.index+' '+t.slice(0,114));
    if(raw.header)assert.ok(t.includes(clean(raw.header)));
    if(raw.footer)assert.ok(t.includes(clean(raw.footer)));
    assert.ok(p.fonts.length);assert.ok(p.matches.length>0);
    assert.doesNotMatch(t,/¶|↵|编辑标记|文字方向|输出设置/u);
  }
}
export async function npFile(c){
  const d=await run(c,'np-file');const p=selector(d.original.blocks[0]);
  const selected=await d.select(p,p,2,9);assert.ok(selected);
  await d.open('file');await d.bounds(1,2);
  const result=await d.exportAs('first',output,true);verifyBook(result,[1,2]);
  assert.equal(result.name,book.replace('.docx','.pdf'));
  assert.ok(clean(result.pages[0].text).includes('这份测试手册用于验证完整文档浏览与原生编辑'));
  await d.finish('F042');
}
export async function npRange(c){
  const d=await run(c,'np-range');const info=await d.open();
  assert.equal(info.count,6);assert.deepEqual([info.from,info.to],['1','6']);
  await d.bounds(2,3);verifyBook(await d.exportAs('pair'),[2,3]);
  await d.bounds(3,3);verifyBook(await d.exportAs('one'),[3]);
  for(const [i,[start,end]] of [[4,3],[0,3],[1,7],['',3],[1,'']].entries()){
    await d.bounds(start,end,false);await d.shot('invalid-'+i);
    assert.equal((await d.jobs()).length,2);
  }
  await d.bounds(2,3);await d.finish('P010');
}
export async function npTools(c){
  const d=await run(c,'np-tools');await d.open('tools');
  await d.bounds(2,3);const rows=[];
  for(const mode of ['markup','final']){
    await d.change(field('文稿状态'),mode);
    const result=await d.exportAs(mode);verifyBook(result,[2,3]);
    rows.push(result.pages.map(p=>[p.size,p.text,p.links]));
  }
  // The original D008 has no revision marks, so both projections must be equal.
  assert.deepEqual(rows[0],rows[1]);await d.end();await d.open('more');
  await d.bounds(2,3);const second=await d.exportAs('local');
  assert.deepEqual(second.pages.map(p=>[p.size,p.text,p.links]),rows[1]);
  for(const entry of ['quick','file']){
    await d.end();await d.open(entry);await d.bounds(2,3);
    const same=await d.exportAs(entry);verifyBook(same,[2,3]);
    assert.deepEqual(same.pages.map(p=>[p.size,p.text,p.links]),rows[1]);
  }
  await d.finish('V005','V055');
}
export async function npMarkup(c){
  const d=await run(c,'np-markup',revisions);await d.open('tools');
  const results=[];
  for(const mode of ['markup','final']){
    await d.change(field('文稿状态'),mode);const r=await d.exportAs(mode);
    results.push(r.pages.map(p=>p.text).join(''));
  }
  assert.notEqual(results[0],results[1]);await d.finish('V005');
}
export async function npJob(c){
  const d=await run(c,'np-job');await d.open();
  assert.deepEqual(await d.jobs(),[]);assert.ok(await d.has(state+'[data-word-pdf-state=idle]'));
  await d.check(sel=>document.querySelector(sel).click(),output);
  await d.observe(state+'[data-word-pdf-state=running]');
  const progress=await d.check(s=>{const e=document.querySelector(s);return {
    phase:e.dataset.wordPdfState,message:e.textContent,visible:e.parentElement.querySelector('progress').checkVisibility()};
  },state);
  d.note('progress',{progress});assert.equal(progress.phase,'running');assert.ok(progress.visible);
  await d.check(sel=>document.querySelector(sel).click(),dlg+' '+btn('取消输出'));
  await d.observe(state+'[data-word-pdf-state=cancelled]');await d.ready();
  await d.shot('cancelled');assert.deepEqual(await d.jobs(),[]);
  await d.check(()=>window.npFailure=true);
  await d.click(output);await d.observe(state+'[data-word-pdf-state=failed]');
  assert.deepEqual(await d.jobs(),[]);await d.shot('failed');
  const result=await d.exportAs('retry',dlg+' '+btn('重试'));
  assert.equal(result.name,book.replace('.docx','.pdf'));
  verifyBook(result,[1,2,3,4,5,6]);
  assert.equal(result.pages.length,d.initial.length);assert.deepEqual(await d.jobs(),[result.name]);
  assert.ok(await d.has(state+'[data-word-pdf-state=complete]'));
  await d.finish('P019');
}
export async function npQuick(c){
  const d=await run(c,'np-quick');await d.open();
  const all=await d.check(printed);const n=all.find(p=>p.pictures.length>0).index;
  await d.bounds(n-1,n);const result=await d.exportAs('two',output,true);verifyBook(result,[n-1,n]);
  assert.ok(result.pages[1].paint.pictures.every(n=>n>0));await d.finish('T008');
}
export async function npMixed(c){
  const d=await run(c,'np-mixed',mixed);await d.open();const k=d.initial.findIndex(p=>p.width!==d.initial[0].width);
  assert.ok(k>0);await d.bounds(k,k+1);const r=await d.exportAs('mixed',output,true);
  assert.notDeepEqual(r.pages[0].size,r.pages[1].size);
  r.pages.forEach((p,i)=>{assert.ok(p.matches.length);assert.ok(clean(p.text).includes(clean(r.paper[i].header)))});
  await d.finish('T008');
}
export async function npNormal(c){
  const d=await run(c,'np-normal');await d.open();await d.bounds(3,3);
  await d.click(field('扫描型 PDF'));await d.click(field('普通 PDF'));
  const plain=await d.exportAs('vector');verifyBook(plain,[3]);
  const p=plain.pages[0];assert.ok(clean(p.text).includes('NB-001'));assert.ok(clean(p.text).includes('北岸'));
  assert.ok(p.paint.tables[0]>100);
  const token=p.tokens.find(([s])=>s.includes('NB'));assert.ok(token);
  const margin=plain.paper[0].table[0][0]*p.size[0];
  d.note('selectable',{row:token,margin,contents:clean(p.text).match(/NB-001.{1,30}/u)?.[0]});
  assert.ok(Math.abs(token[1]-margin)<35);
  await d.click(field('扫描型 PDF'));
  const scan=await d.exportAs('scanned');
  assert.equal(scan.pages[0].text,'');assert.deepEqual(scan.pages[0].size,p.size);
  assert.ok(scan.pages[0].paint.tables[0]>100);assert.notEqual(scan.bytes.length,plain.bytes.length);
  await d.finish('P006','P007');
}
export async function npCurrent(c){
  const d=await run(c,'np-current');await d.choose(4,3);await d.open();
  await d.click(dlg+' '+btn('末页'));await d.shot('last');await d.change(scope,'current');
  const report=await d.exportAs('current');verifyBook(report,[2]);await d.finish('P008');
}
export async function npInk(c){
  const d=await run(c,'np-ink');await d.open();await d.bounds(2,3);
  await d.click(dlg+' .word-pdf-advanced summary');await d.change(field('水印文字'),'DRAFT-381');
  for(const pos of ['diagonal','bottom']){
    await d.change(field('水印位置'),pos);
    const r=await d.exportAs(pos,output,true);assert.ok(r.pages.every(p=>clean(p.text).includes('DRAFT-381')));
  }
  assert.ok(!(await d.check(s=>[...document.querySelectorAll(s)].some(p=>p.textContent.includes('DRAFT-381')),body)));
  await d.finish('P015');
}


export async function npZoom(c){
  const d=await run(c,'np-zoom');await d.open();
  const pager=dlg+' .word-print-navigation input[type=number]',initial=await d.check(printed);
  const check=async(tag,n)=>{
    const x=+(await d.read(pager,'value'));d.note(tag,{n,x});assert.equal(x,n);
  };
  await d.click(dlg+' '+btn('末页'));await check('last',6);
  await d.click(dlg+' .word-print-navigation '+btn('上一页'));await check('previous',5);
  await d.click(dlg+' '+btn('首页'));await check('first',1);
  await d.click(dlg+' .word-print-navigation '+btn('下一页'));await check('next',2);
  for(const n of [4,7,0]){
    await d.change(pager,n);await check('number-'+n,Math.min(6,Math.max(1,n)));
  }
  const current=()=>d.read(dlg+' [data-word-print-zoom]','value');
  const a=await current();await d.click(dlg+' .word-print-navigation '+btn('放大'));const b=await current();
  await d.shot('plus');await d.click(dlg+' .word-print-navigation '+btn('缩小'));const z=await current();
  d.note('zoom',{a,b,z});assert.ok(parseFloat(b)>parseFloat(a));assert.equal(parseFloat(a),parseFloat(z));
  await d.bounds(1,1);const report=await d.exportAs('zoomed');assert.deepEqual(report.paper[0].size,initial[0].size);
  await d.finish('P004');
}
export async function npSelect(c){
  const d=await run(c,'np-select');await d.choose(4,3);const first=await d.open();await d.end();
  assert.ok(first.items.some(([k,disabled])=>k==='selection'&&disabled));
  for(const [id,a,b,x,y] of [['across',10,13,2,16],['part',4,4,7,20]]){
    await d.check(()=>getSelection().removeAllRanges());await d.idle();
    if(id==='part')await d.choose(4,3);
    const p=d.original.blocks[a],t=d.original.blocks[b];
    const selected=await d.select(selector(p),selector(t),x,y);await d.idle();
    const live=await d.check(()=>getSelection().toString());d.note(id+'-range',{selected,live});assert.equal(live,selected);
    await d.open('file',id);await d.change(scope,'selection');
    const r=await d.exportAs(id);const projected=clean(r.pages.map(o=>o.text).join(''));
    const expected=d.original.blocks.slice(a,b+1).map((b,i,list)=>b.text.slice(i===0?x:0,i===list.length-1?y:undefined)).join('');
    d.note(id+'-selection',{projected,expected});
    assert.ok(r.paper.every(o=>!o.header&&!o.footer));assert.equal(projected,a===10?'•'+clean(expected):clean(expected));await d.end();
  }
  await d.check(()=>window.npDone());d.done('P009');
}
const details=dlg+' .word-pdf-details[open]';
const settings=async d=>{await d.click(dlg+' '+btn('输出设置'));await d.observe(details)};
const checkOption=(d,label)=>d.read(details+' input[aria-label='+q(label)+']','checked');
const toggle=(d,label)=>d.click(details+' input[aria-label='+q(label)+']');
export async function npSettings(c){
  const d=await run(c,'np-settings');await d.open();await settings(d);
  const disabled=await d.read(details+' input[aria-label="批注"]','disabled');d.note('no-comments',{disabled});assert.ok(disabled);
  const read=()=>Promise.all(['超链接','脚注和尾注链接'].map(k=>checkOption(d,k)));
  const initial=await read();assert.deepEqual(initial,[true,true]);
  for(const ok of [false,true]){
    await toggle(d,'超链接');await toggle(d,'脚注和尾注链接');
    await d.click(details+' '+btn(ok?'确定':'取消'));await d.ready();
    await settings(d);const values=await read();d.note(ok?'saved':'restored',{values});assert.deepEqual(values,[!ok,!ok]);await d.shot(ok?'accepted':'cancelled');
  }
  await d.click(details+' '+btn('取消'));await d.finish('P028','P021');
}
export async function npComments(c){
  const d=await run(c,'np-comments',comments);await d.open();
  await settings(d);const keys=['批注','超链接','脚注和尾注链接'];
  const values=()=>Promise.all(keys.map(k=>checkOption(d,k)));const base=await values();
  for(const ok of [false,true]){
    for(const k of keys)await toggle(d,k);
    await d.click(details+' '+btn(ok?'确定':'取消'));await d.ready();
    await settings(d);const actual=await values();d.note('draft-'+ok,{actual,base});assert.deepEqual(actual,ok?base.map(v=>!v):base);await d.shot('draft-'+ok);
  }
  await d.click(details+' '+btn('取消'));const visible=await d.exportAs('marked');
  const messages=await d.check(s=>[...document.querySelectorAll(s+' .word-print-comment-message')].map(n=>n.textContent),sheets);
  const anchors=await d.check(s=>[...document.querySelectorAll(s+' .word-print-comment-marker')].map(n=>[n.textContent,n.parentElement.dataset.paragraph]),sheets);
  d.note('annotations',{messages,anchors,comments:d.original.comments});
  assert.ok(anchors.some(([text,pid])=>text==='[1,2]'&&pid==='word:para:27000105'));
  const authors=new Set(d.original.comments.map(m=>m.author));
  assert.ok([...authors].every(author=>messages.some(line=>line.includes(author))));
  assert.ok(visible.pages[0].text.includes('[1,2]'));
  assert.ok(messages.length>0);const marked=clean(visible.pages.map(p=>p.text).join(''));
  assert.ok(messages.every(t=>marked.includes(clean(t))));
  await settings(d);await toggle(d,'批注');await d.click(details+' '+btn('确定'));
  const simple=await d.exportAs('final');const final=clean(simple.pages.map(p=>p.text).join(''));assert.ok(messages.every(t=>!final.includes(clean(t))));
  assert.equal(await d.has(sheets+' .word-print-comment-marker'),false);
  assert.ok(!final.includes('[1,2]'));
  await d.finish('P021','P028');
}
export async function npLinks(c){
  const d=await run(c,'np-links',toc);await d.open('tools');
  const shown=await d.exportAs('links');const targets=shown.pages.flatMap(p=>p.links.map(a=>a.page));
  assert.ok(targets.includes(2)&&targets.includes(3));
  await settings(d);await toggle(d,'超链接');await d.click(details+' '+btn('确定'));
  const plain=await d.exportAs('without');
  assert.ok(plain.pages.every(p=>!p.links.length));
  assert.deepEqual(plain.pages.map(p=>clean(p.text)),shown.pages.map(p=>clean(p.text)));
  await d.finish('V005','P022');
}


async function noteLinks(c,fixture,key){
  const d=await run(c,key,fixture);await d.open('tools');
  const yes=await d.exportAs('links');const found=yes.pages.flatMap(p=>p.links).filter(x=>!x.url);
  d.note('targets',{found,references:yes.paper.flatMap(p=>p.links)});
  assert.ok(found.length>=(fixture===book?2:6));assert.ok(found.every(x=>x.page>=1&&x.page<=yes.pages.length));
  await settings(d);await toggle(d,'脚注和尾注链接');await d.click(details+' '+btn('确定'));
  const no=await d.exportAs('removed');
  assert.deepEqual(yes.pages.map(p=>clean(p.text)),no.pages.map(p=>clean(p.text)));
  const kept=no.pages.flatMap(p=>p.links);
  assert.ok(kept.every(x=>!!x.url));
  if(fixture===notes)assert.equal(kept[0].url,'https://example.org/inspection-note');
  await settings(d);await toggle(d,'脚注和尾注链接');await toggle(d,'超链接');await d.click(details+' '+btn('确定'));
  const notesOnly=await d.exportAs('only-notes');
  assert.deepEqual(notesOnly.pages.flatMap(p=>p.links),found);
  await d.finish(...(fixture===book?['P023','V005','P022']:['P023']));
}
export const npNotes=c=>noteLinks(c,book,'np-notes');
export const npEndnotes=c=>noteLinks(c,notes,'np-endnotes');
export async function npExternal(c){
  const d=await run(c,'np-external',external);await d.open();
  const yes=await d.exportAs('enabled');const urls=yes.pages.flatMap(p=>p.links).map(a=>a.url);
  const original=yes.paper.flatMap(p=>p.links.map(a=>a[1])).filter(h=>/^https?:/u.test(h));
  d.note('url-targets',{urls,original});
  assert.ok(original.length&&original.every(target=>urls.includes(target)||urls.includes(new URL(target).href)));
  await settings(d);await toggle(d,'超链接');await d.click(details+' '+btn('确定'));
  const no=await d.exportAs('disabled');assert.ok(no.pages.every(p=>!p.links.length));
  assert.deepEqual(yes.pages.map(p=>clean(p.text)),no.pages.map(p=>clean(p.text)));await d.finish('P022');
}


export async function npQuality(c){
  const d=await run(c,'np-quality');const results=[];
  const source=await originalLayer(c,book);d.note('original',{source});
  for(const [i,quality] of ['high','standard','low'].entries()){
    await d.open('quick',quality);await d.bounds(4,4);await d.change(field('图片质量'),quality);
    const report=await d.exportAs(quality);
    verifyBook(report,[4]);const p=report.pages[0];
    const original=report.paper[0].pictures[0].slice(0,2);
    results.push({quality,original,bytes:report.bytes.length,pixels:p.images,ink:p.paint.pictures});
    if(i===0){
      assert.ok(p.images.some(a=>a[0]===original[0]&&a[1]===original[1]));
      assert.ok(p.layers.some(a=>a.pixels===source.pixels));
    }
    assert.ok(p.paint.pictures[0]>500);
    if(i<2)await d.end();
  }
  d.note('comparison',{results});
  const widths=results.map(r=>Math.max(...r.pixels.map(([x])=>x)));
  assert.ok(widths[0]>=widths[1]&&widths[1]>widths[2]);
  assert.equal(new Set(results.map(r=>r.bytes)).size,3);await d.finish('P011','P012','P013');
}
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
export async function npRead(c){
  const d=await run(c,'np-read');await d.open();await d.bounds(3,3);
  const pdf=await d.exportAs('selectable');await d.end();await d.check(()=>window.npDone());
  await c.toggleMax(false);const file='.file-row[aria-label='+q(pdf.name)+']';
  if(!await d.has(file)){
    await d.check(()=>{
      const list=document.querySelector('.file-list');
      list.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,clientX:82,clientY:120}));
    });
    const reload=await d.check(()=>[...document.querySelectorAll('.menu [role=menuitem]')].map(n=>n.ariaLabel));
    d.note('reload',{reload});
    const name=reload.find(n=>/刷新|重新加载|重载/u.test(n));if(name)await d.click('.menu '+btn(name));
  }
  await c.openOffice(pdf.name,'.pdf-stage[data-page="1"]');
  await d.click('button.document-mode[aria-label="编辑"]');
  const page='.pdf-stage[data-page="1"] ',text=page+'[data-office-pdf-text]';
  await d.observe(text);const memory=await installMemoryClipboard(c);
  try{
    const runs=await d.check(s=>[...document.querySelectorAll(s)].map(n=>n.textContent),text);
    d.note('reader',{runs});assert.ok(runs.join('').includes('NB-001'));
    const selected=await d.check(s=>{
      const chars=[...document.querySelectorAll(s)];
      const idx=chars.map(n=>n.textContent).join('').indexOf('NB-001'),n=chars[idx];
      n.scrollIntoView({block:'center'});const range=document.createRange();
      range.setStart(n.firstChild,0);range.setEnd(chars[idx+5].firstChild,1);
      getSelection().removeAllRanges();getSelection().addRange(range);
      const r=range.getBoundingClientRect();n.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+1,clientY:r.top+1}));
      return getSelection().toString();
    },text);
    const copied=await d.check(s=>{
      const data=new DataTransfer();const event=new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true});
      document.querySelector(s).dispatchEvent(event);return {value:data.getData('text/plain'),handled:event.defaultPrevented};
    },page+'.pdf-text');
    d.note('copy',{selected,copied});assert.deepEqual(copied,{value:'NB-001',handled:true});await d.shot('copied');
    await d.check(()=>{const n=document.querySelector('.document-pane');n.tabIndex=-1;n.focus()});
    for(const type of ['keyDown','keyUp'])await c.call('Input.dispatchKeyEvent',{type,key:'f',code:'KeyF',windowsVirtualKeyCode:70,modifiers:process.platform==='darwin'?4:2});
    const search='.form-popover input[aria-label="查找"]';await d.observe(search);
    await c.valueOf(search,'北岸');await d.check(()=>document.querySelector('.form-popover form').requestSubmit());
    await d.observe('[role=menuitem][aria-label="页码 1"]');await d.shot('search');
    d.note('search',{value:'北岸',pages:[1]});
  }finally{await memory.dispose()}
  d.done('P006');
}


export async function npQueue(c){
  const d=await run(c,'np-queue');await d.open();await d.bounds(2,3);
  await d.click(dlg+' '+btn('移除文件'));await d.observe(output+':disabled');
  const empty=await d.check((s,b)=>({
    pages:document.querySelectorAll(s).length,add:document.querySelector(b).checkVisibility(),disabled:document.querySelector('[data-word-print-export-pdf]').disabled,
  }),sheets,dlg+' '+btn('添加当前文件'));
  d.note('empty',{empty});assert.deepEqual(empty,{pages:0,add:true,disabled:true});await d.shot('empty');
  await d.click(dlg+' '+btn('添加当前文件'));await d.ready();
  assert.equal(await d.read(dlg+' .word-pdf-source','textContent'),book);
  const r=await d.exportAs('restored');verifyBook(r,[2,3]);await d.finish('P001');
}
export async function npRename(c){
  const d=await run(c,'np-rename');await d.open();await d.bounds(1,1);
  const name=field('输出文件名');await d.click(dlg+' '+btn('更名'));
  const selected=await d.check(s=>{const n=document.querySelector(s);return [n===document.activeElement,n.selectionStart,n.selectionEnd,n.value]},name);
  d.note('select-name',{selected});assert.deepEqual(selected,[true,0,book.length-5,book.slice(0,-5)]);
  for(const bad of ['','   ','12/16','\\','a*b','?','x:y','..']){
    await d.change(name,bad,'input');await d.observe(output+':disabled');
    const error=await d.read(dlg+' .word-pdf-error','textContent');
    d.note('invalid-name',{bad,error});assert.ok(error);assert.deepEqual(await d.jobs(),[]);
  }
  await d.shot('invalid');const base='北湾核对 (QA)';
  await d.change(name,base+'.pdf','input');
  const first=await d.exportAs('original');assert.equal(first.name,base+'.pdf');
  await d.bounds(2,2);await d.change(name,base,'input');const duplicate=await d.exportAs('duplicate');
  assert.equal(duplicate.name,base+' (2).pdf');
  for(const item of [first,duplicate])assert.equal(sha(readFileSync(join(c.project,item.name))),sha(item.bytes));
  assert.equal(await d.read(dlg+' .word-pdf-source','textContent'),book);await d.finish('P005');
}


const md='文档信息',marks='书签',headingOpt='将标题样式输出为书签',styleOpt='将其他样式输出为书签',customOpt='将自定义样式输出为书签';
const setOptions=async(d,...names)=>{
  await settings(d);
  for(const s of names)await toggle(d,s);
  await d.click(details+' '+btn('确定'));await d.ready();
};
export async function npInfo(c){
  const d=await run(c,'np-info');await d.open();await d.bounds(2,2);
  await settings(d);
  const defaults=await Promise.all([md,marks,headingOpt,styleOpt,customOpt].map(k=>checkOption(d,k)));
  d.note('defaults',{defaults});assert.deepEqual(defaults,[true,false,true,false,false]);await d.shot('defaults');
  await d.click(details+' '+btn('取消'));
  const yes=await d.exportAs('properties');
  assert.equal(yes.info.Title,'北湾观测站运行手册');assert.equal(yes.info.Author,'Echo Ink QA');
  assert.equal(yes.info.Subject,'Synthetic document regression');
  await setOptions(d,md);const no=await d.exportAs('without');
  for(const k of ['Title','Author','Subject','Keywords'])assert.equal(no.info[k],undefined);
  assert.ok(!no.bytes.includes('Synthetic document regression')&&!no.bytes.includes(book.slice(0,-5)));
  assert.equal(yes.pages[0].text,no.pages[0].text);
  await d.finish('P020');
}
const verifyHeadings=(info)=>{
  const expected=info.paper.flatMap((p,i)=>p.headings.map(([title,level,fraction])=>({
    title,page:i+1,depth:Number(level),top:(1-fraction)*info.pages[i].size[1]
  })));
  assert.ok(expected.length>0);assert.equal(expected.length,info.outlines.length);
  for(const [i,o] of info.outlines.entries()){
    const e=expected[i];assert.equal(e.title,o.title);assert.equal(e.depth,o.depth);assert.equal(e.page,o.page);
    assert.ok(Math.abs(e.top-o.top)<1);
  }
};
export async function npStyles(c){
  const d=await run(c,'np-styles');await d.open();
  const first=await d.exportAs('headings');verifyHeadings(first);
  await setOptions(d,headingOpt,marks);const empty=await d.exportAs('no-named');
  assert.deepEqual(empty.outlines,[]);assert.equal((d.original.bookmarks||[]).filter(m=>!m.name.startsWith('_')).length,0);
  await settings(d);await toggle(d,headingOpt);await toggle(d,styleOpt);
  const names=details+' [aria-label="其他样式"]',level=details+' [aria-label="其他样式层级"]';
  await d.change(names,'ListBullet');await d.change(level,2);await d.shot('levels');
  await d.click(details+' '+btn('确定'));
  const both=await d.exportAs('other');
  const added=d.original.blocks.filter(b=>b.styleId==='ListBullet').map(b=>b.text);
  const actual=both.outlines.filter(o=>o.depth===2);d.note('extra',{added,actual});assert.equal(added.length,3);
  assert.ok(actual.every(t=>t.page===2));assert.deepEqual(actual.map(o=>o.title),added);
  assert.deepEqual(both.outlines.filter(o=>o.depth===1),first.outlines);
  await d.finish('P024','P025','P026');
}
export async function npLevels(c){
  const d=await run(c,'np-levels',toc);await d.open();
  const report=await d.exportAs('titles');verifyHeadings(report);
  assert.deepEqual(report.outlines.map(o=>o.depth),[1,2,1,2,3]);
  await setOptions(d,headingOpt);
  const plain=await d.exportAs('off');assert.deepEqual(plain.outlines,[]);
  assert.deepEqual(plain.pages.map(p=>p.text),report.pages.map(p=>p.text));await d.finish('P025');
}


export async function npRefresh(c){
  const d=await run(c,'np-refresh');await d.open();await d.bounds(2,3);
  const reload=dlg+' '+btn('刷新预览');
  await d.check(()=>{
    const original=Node.prototype.cloneNode;
    Node.prototype.cloneNode=function(...args){
      if(this instanceof HTMLElement&&this.classList.contains('office-page')){
        Node.prototype.cloneNode=original;
        throw new Error('Page preparation interrupted');
      }
      return original.apply(this,args);
    };
    return true;
  });
  await d.click(reload);await d.observe(output+':disabled');
  const state=await d.read(dlg+' .word-print-status','textContent');
  d.note('failed-preview',{state});assert.equal(state,'Page preparation interrupted');
  assert.deepEqual(await d.check(printed),[]);assert.deepEqual(await d.jobs(),[]);await d.shot('blank');
  await d.click(reload);const retry=await d.exportAs('retry');verifyBook(retry,[2,3]);
  await d.end();await d.check(()=>window.npDone());await c.toggleMax(false);
  const next=await run(c,'np-refresh-mixed',mixed);await next.open();
  await next.click(reload);await next.bounds(1,1);
  const another=await next.exportAs('changed');
  assert.equal(another.name,mixed.replace('.docx','.pdf'));
  assert.ok(another.pages[0].matches.length);assert.ok(clean(another.pages[0].text).includes('混合纸张与分节'));
  await next.finish('P003');
}


function layer(width,height,rgba){
  const alphas=new Set();
  for(let i=3;i<rgba.length;i+=4)alphas.add(rgba[i]);
  return {width,height,alpha:[Math.min(...alphas),Math.max(...alphas)],pixels:sha(rgba)};
}
async function originalLayer(c,file){
  const data=unzipSync(readFileSync(join(c.project,file)))['word/media/image1.png'];
  const img=await loadImage(data),{width,height}=img;
  const ctx=createCanvas(width,height).getContext('2d');ctx.drawImage(img,0,0);
  return layer(width,height,ctx.getImageData(0,0,width,height).data);
}
export async function npAlpha(c){
  const d=await run(c,'np-alpha',alpha);
  const source=await originalLayer(c,alpha);d.note('original',{source});assert.deepEqual(source.alpha,[0,255]);
  await d.open();await d.change(field('图片质量'),'high');
  const r=await d.exportAs('transparent',output,true);
  const layers=r.pages.flatMap(p=>p.layers??[]);d.note('layers',{layers});
  assert.ok(layers.some(v=>v.width===source.width&&v.height===source.height&&v.alpha[0]===0&&v.alpha[1]===255));
  await d.finish('P011');
}


const gallery='.word-paragraph-gallery[role=dialog]';
async function pickStyle(d,id){
  await d.tab('home');await d.click(ribbon+'.word-quick-styles '+btn('样式图库')+':enabled');await d.observe(gallery);
  const tile=id?gallery+' [data-word-paragraph-style="'+id+'"]':gallery+' '+btn('新建样式');
  await d.observe(tile);await d.check(s=>document.querySelector(s).scrollIntoView({block:'center'}),tile);await d.click(tile);
}
const styleProjection=w=>({blocks:w.blocks.map(p=>[p.text,p.styleId]),sections:w.sections.map(s=>s.id),
  custom:w.styles.filter(s=>s.customStyle).map(s=>s.id)});


export async function npSkip(c){
  const d=await run(c,'np-skip',toc,styleProjection);
  const index=d.original.blocks.findIndex(b=>b.styleId==='Heading2');assert.ok(index>0);
  await d.choose(index,2);
  const {after}=await d.edit('skip',()=>pickStyle(d,'Heading3'));assert.equal(after.blocks[index].styleId,'Heading3');
  await d.cold('skip',true);await d.open();
  const result=await d.exportAs('skip');
  assert.deepEqual(result.paper.flatMap(p=>p.headings.map(a=>Number(a[1]))),[1,3,1,2,3]);
  assert.deepEqual(result.outlines.map(o=>o.depth),[1,2,1,2,3]);
  await d.finish('P025');
}


export async function npCustom(c){
  const d=await run(c,'np-custom',book,styleProjection);
  const name='PostExportLevel',form='.form-popover form',input=s=>form+' [aria-label="'+s+'"]';
  await d.choose(4,2);await pickStyle(d,'');await d.observe(input('样式名称'));
  for(const [k,v] of [['样式名称',name],['父样式','Normal'],['后续段落样式','Normal'],['创建后','apply']])await c.valueOf(input(k),v);
  await d.shot('create');const edit=await d.edit('created',()=>d.click(form+' button[type=submit]:enabled'));
  assert.equal(edit.after.blocks[4].styleId,name);
  await d.choose(5,2);const next=await d.edit('second',()=>pickStyle(d,name));assert.equal(next.after.blocks[5].styleId,name);
  await d.cold('custom',true);
  await d.open();await settings(d);await toggle(d,customOpt);
  await d.change(details+' [aria-label="自定义样式"]',name);await d.change(details+' [aria-label="自定义样式层级"]',2);await d.shot('custom-level');
  await d.click(details+' '+btn('确定'));
  const report=await d.exportAs('custom');
  const extra=report.outlines.filter(o=>o.depth===2);
  assert.equal(extra.length,2);assert.ok(extra.every(o=>o.page===2));assert.ok(extra[0].top>extra[1].top);
  assert.deepEqual(extra.map(o=>clean(o.title)),[4,5].map(i=>clean(d.original.blocks[i].text)));
  await d.end();
  await d.check(()=>getSelection().removeAllRanges());await d.idle();
  await d.clickGlyph(selector(d.original.blocks[4]),2);await d.idle();
  for(const i of [4,5]){
    await d.choose(i,2);const remove=await d.edit('remove-'+i,()=>pickStyle(d,'Normal'));
    assert.notEqual(remove.after.blocks[i].styleId,name);
  }
  await d.cold('removed',true);
  await d.open('quick','reset');await settings(d);
  const list=await d.check(s=>[...document.querySelector(s).options].map(n=>n.value),details+' [aria-label="自定义样式"]');
  assert.ok(!list.includes(name));d.note('remaining-options',{list});await d.shot('removed');
  await d.click(details+' '+btn('确定'));
  const reset=await d.exportAs('plain');assert.ok(reset.outlines.every(o=>o.depth!==2));
  await d.finish('P027');
}


export async function npNamed(c){
  const d=await run(c,'np-named',book,w=>({...styleProjection(w),marks:(w.bookmarks??[]).map(m=>[m.name,m.startParagraphId])}));
  const attach=async(i,name)=>{
    await d.choose(i,1);const s=selector(d.original.blocks[i]);await d.select(s,s,0,3);
    await d.tab('insert');await d.button('书签');
    const field='.form-popover input[aria-label="书签名"]';await d.observe(field);await c.valueOf(field,name);
    const {after}=await d.edit('mark-'+i,()=>d.click('.form-popover button[type=submit]'));
    assert.ok(after.bookmarks.some(m=>m.name===name&&m.startParagraphId===d.original.blocks[i].id));
  };
  const same=d.original.blocks[3].text;
  await attach(12,'DataCheck');await attach(3,same);
  await d.cold('bookmarks',true);
  await d.open();await setOptions(d,marks,headingOpt);
  const only=await d.exportAs('named');
  assert.deepEqual(only.outlines.map(o=>[o.title,o.page]),[[same,2],['DataCheck',3]]);
  await setOptions(d,headingOpt);
  const all=await d.exportAs('merged');const selected=all.outlines.filter(o=>[same,'DataCheck'].includes(o.title));
  assert.deepEqual(selected,only.outlines);
  assert.ok(all.outlines.length>selected.length);
  await d.finish('P024');
}

export const folderFixtures=[book,mixed];
const folderDlg=dlg+' .word-pdf-folders[open]';
const row=i=>folderDlg+' .word-pdf-file:nth-child('+i+')';
const control=(i,label)=>row(i)+' [aria-label='+q(label)+']';
const picker='.path-picker[open]';
const folderClick=(d,text)=>d.click(folderDlg+' '+btn(text));
const pdfs=path=>readdirSync(path).filter(n=>/\.pdf$/iu.test(n)).sort();
const directoryProof=path=>{
  const bytes=readFileSync(path),{ino,mtimeMs}=statSync(path);
  return {path,ino,mtimeMs,sha256:sha(bytes),length:bytes.length};
};
async function navigatePicker(c,d,path){
  await d.observe(picker+' .path-picker-list[aria-busy="false"]');
  await d.check((selector,path)=>{
    const n=document.querySelector(selector);
    n.value=path;n.form.requestSubmit();
  },picker+' .path-picker-toolbar input',path);
  await c.waitForFolder(path);
}
async function folderQueue(c,d,prefix=''){
  await d.click(dlg+' '+btn('输出到文件夹…'));
  await d.observe(row(1));await d.observe(folderDlg+' '+btn('开始输出')+':enabled');
  const state=async label=>{
    label=prefix+label;
    const result=await d.check(sel=>{
      const root=document.querySelector(sel),choice=n=>root.querySelector('input[value="'+n+'"]').checked;
      return {original:choice('original'),custom:choice('custom'),
        path:root.querySelector('.word-pdf-destination').textContent,
        summary:root.querySelector('.word-pdf-summary').textContent,
        rows:Array.from(root.querySelectorAll('.word-pdf-file'),entry=>{
          const name=entry.querySelector('strong');
          const [base,range,quality]=entry.querySelectorAll('input,select');
          return {name:name.textContent,path:name.title,base:base.value,range:range.value,quality:quality.value,
            locked:[base,range,quality].every(x=>x.disabled),state:entry.dataset.state??'new',result:entry.querySelector('output').textContent};
        })};
    },folderDlg);
    d.note(label,result);await d.shot(label);return result;
  };
  const initial=await state('folder-defaults');
  assert.ok(initial.original&&!initial.custom);
  assert.equal(initial.rows.length,1);
  assert.deepEqual(initial.rows[0],{name:book,path:join(c.project,book),base:book.slice(0,-5),range:'1-6',quality:'standard',locked:false,state:'new',result:''});
  const change=(i,label,value)=>d.change(control(i,label),value,'input');
  const run=async(expected,retry=false)=>{
    const label=retry?'重试未完成的文件':'开始输出';
    await d.observe(folderDlg+' '+btn(label)+':enabled:not([hidden])');
    await folderClick(d,label);
    await c.until(()=>d.check((sel,states)=>{
      const root=document.querySelector(sel);
      return !root.querySelector('.word-pdf-queue').inert&&
        states.every((value,index)=>root.querySelectorAll('.word-pdf-file')[index]?.dataset.state===value);
    },folderDlg,expected),'folder output '+expected.join('/')).catch(async error=>{await state('unexpected');throw error});
    const result=await state(retry?'retried':'first-attempt');
    assert.deepEqual(result.rows.map(r=>r.locked),expected.map(s=>s==='complete'));
    for(const r of result.rows)if(r.state==='failed')assert.match(r.result,/输出失败/u);
    return result;
  };
  const close=async()=>{
    await folderClick(d,'关闭');
    await c.until(async()=>!await d.has(folderDlg),'return to single file PDF');
    await d.ready();assert.deepEqual(await d.jobs(),[]);
  };
  const verify=async(path,paper,tag)=>{
    const proof=directoryProof(path),bytes=readFileSync(path);
    assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
    const save=(file,data)=>{if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,file),data)};
    save(tag+'.pdf',bytes);
    const result=await inspect(bytes,paper,tag,save,true);
    d.note(tag,{proof,paper,...result});
    return {...result,paper};
  };
  return {initial,change,state,run,close,verify};
}

// A second real document is opened through the file menu from its own
// working directory. Only that directory becomes read-only during export.
export async function npMultiple(c){
  const d=await run(c,'np-multiple');
  const reference=assertTestCopy(c.project,mixed),id=await c.activeDocument();
  const dir=mkdtempSync(join(c.project,'secondary-')),copy=join(dir,mixed);
  copyFileSync(join(c.project,mixed),copy);
  const before=directoryProof(copy);assert.equal(before.sha256,reference.hash);
  await d.click(ribbon+'.office-file-menu');await d.click('[role=menuitem][aria-label="打开"]');
  await d.click('.word-open-document[open] '+btn('浏览'));
  await navigatePicker(c,d,dir);
  const selected=picker+' .path-picker-row[data-path='+q(copy)+']';
  await d.click(selected);await d.observe(selected+'[aria-selected="true"]');
  await d.click(picker+' .path-picker-accept:enabled');
  await c.until(async()=>!await d.has(picker)&&(await d.status()).path===copy,'secondary draft path');
  await d.observe(body);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await d.has(edit))await d.click(edit);
  const peer=await d.status();assert.notEqual(peer.id,id);
  await d.click(ribbon+btn('导出 PDF'));await d.ready();
  const pages=await d.check(printed);
  const k=pages.findIndex(p=>p.size[0]!==pages[0].size[0]);assert.ok(k>0);
  const other=pages.slice(k-1,k+1);
  d.note('mixed-reference',{copy:before,peer:peer.id,revision:peer.revision,pages:other});
  await d.shot('mixed-reference');await d.click(dlg+' '+btn('关闭'));
  await c.until(async()=>!await d.has(dlg),'close reference preview');
  await d.click('.tab[data-document-id='+q(id)+'] button.title');
  await c.until(async()=>await c.activeDocument()===id,'return to primary document');
  await d.observe(body);await d.open();
  const first=(await d.check(printed)).slice(1,3),batch=await folderQueue(c,d);
  const add=async()=>{
    await d.observe(folderDlg+' '+btn('添加文件')+':enabled');
    await folderClick(d,'添加文件');await d.observe(row(2));
    await d.observe(folderDlg+' '+btn('添加文件')+':disabled');
    assert.equal(await d.read(row(2)+' strong','title'),copy);
  };
  await batch.change(1,'输出文件名','book-pages');await batch.change(1,'页范围','2-3');
  await batch.change(1,'图片质量','high');
  await add();await d.click(row(2)+' '+btn('移除文件'));assert.ok(!await d.has(row(2)));
  await add();await batch.change(2,'输出文件名','section-pages.pdf');
  await batch.change(2,'页范围','1-'+(pages.length+1));
  await d.observe(folderDlg+' '+btn('开始输出')+':disabled');
  assert.equal(await d.read(control(2,'页范围'),'ariaInvalid'),'true');
  await batch.change(2,'页范围',k+'-'+(k+1));
  await batch.change(2,'图片质量','low');
  const plan=await batch.state('per-file-settings');
  assert.deepEqual(plan.rows.map(r=>[r.name,r.range,r.base,r.quality]),[
    [book,'2-3','book-pages','high'],[mixed,k+'-'+(k+1),'section-pages.pdf','low']]);
  assert.deepEqual(pdfs(dir),[]);
  const main=join(c.project,'book-pages.pdf'),second=join(dir,'section-pages.pdf');
  const old=pdfs(c.project);assert.ok(!old.includes('book-pages.pdf'));
  const mode=statSync(dir).mode&0o777;
  try{
    chmodSync(dir,0o555);
    const attempt=await batch.run(['complete','failed']);
    assert.equal(attempt.rows[0].result,main);assert.deepEqual(pdfs(dir),[]);
    assert.deepEqual(pdfs(c.project),[...old,'book-pages.pdf'].sort());
  }finally{chmodSync(dir,mode)}
  const complete=directoryProof(main);
  const retried=await batch.run(['complete','complete'],true);
  assert.deepEqual(retried.rows.map(r=>r.result),[main,second]);
  assert.deepEqual(pdfs(c.project),[...old,'book-pages.pdf'].sort());
  assert.deepEqual(pdfs(dir),['section-pages.pdf']);
  assert.deepEqual(directoryProof(main),complete);
  verifyBook(await batch.verify(main,first,'multiple-book'),[2,3]);
  const print=await batch.verify(second,other,'multiple-mixed');
  assert.notDeepEqual(print.pages[0].size,print.pages[1].size);
  for(const [i,p] of print.pages.entries()){
    assert.ok(p.matches.length);assert.ok(clean(p.text).includes(clean(other[i].header)));
    assert.ok(!clean(p.text).includes('北湾观测站运行手册'));
  }
  const after=await c.host.runtime.dispatch('document.status',{id:peer.id});
  assert.equal(after.revision,peer.revision);assert.equal(after.dirty,peer.dirty);
  assert.deepEqual(directoryProof(copy),before);assert.equal(reference.check(),reference.hash);
  await batch.close();await d.finish('P002');
}

export async function npFolders(c){
  const d=await run(c,'np-folders');
  const folder=mkdtempSync(join(c.project,'destination-'));
  const old=pdfs(c.project),leaf='selected-pages.pdf',source=join(c.project,leaf),original=join(folder,leaf);
  assert.ok(!old.includes(leaf));
  await d.open();
  const paper=(await d.check(printed)).slice(1,2);
  const choose=async(cancel=false,stage='source')=>{
    await folderClick(d,'选择目录…');await navigatePicker(c,d,folder);
    await d.shot(cancel?stage+'-cancel-picker':'choose-picker');
    await d.click(cancel?picker+' '+btn('取消'):picker+' .path-picker-accept:enabled');
    await c.until(async()=>!await d.has(picker),'return to folder queue');await d.idle();
  };
  const first=await folderQueue(c,d);
  await first.change(1,'输出文件名','../blocked');await d.observe(folderDlg+' '+btn('开始输出')+':disabled');
  await first.change(1,'输出文件名',leaf);await first.change(1,'页范围','2');
  const prior=await first.state('before-cancel');await choose(true);
  assert.deepEqual(await first.state('after-cancel'),prior);
  assert.deepEqual(pdfs(c.project),old);assert.deepEqual(pdfs(folder),[]);
  const created=await first.run(['complete']);
  assert.equal(created.rows[0].result,source);
  verifyBook(await first.verify(source,paper,'source-folder'),[2]);
  await first.close();
  const stable=directoryProof(source);
  copyFileSync(source,original);const sentinel=directoryProof(original);
  const next=await folderQueue(c,d,'custom-');
  await next.change(1,'输出文件名',leaf);await next.change(1,'页范围','3');
  await choose();
  const custom=await next.state('custom');
  assert.ok(custom.custom&&!custom.original);assert.equal(custom.path,folder);
  await choose(true,'custom');assert.deepEqual(await next.state('custom-cancel'),custom);
  const mode=statSync(folder).mode&0o777;
  try{
    chmodSync(folder,0o555);
    await next.run(['failed']);
    assert.deepEqual(pdfs(folder),[leaf]);assert.deepEqual(directoryProof(original),sentinel);
  }finally{chmodSync(folder,mode)}
  const result=await next.run(['complete'],true);
  const expected=join(folder,'selected-pages-2.pdf');
  assert.equal(result.rows[0].result,expected);
  assert.deepEqual(pdfs(folder),['selected-pages-2.pdf',leaf]);
  assert.deepEqual(directoryProof(source),stable);assert.deepEqual(directoryProof(original),sentinel);
  assert.deepEqual(pdfs(c.project),[...old,leaf].sort());
  verifyBook(await next.verify(expected,(await d.check(printed)).slice(2,3),'custom-folder'),[3]);
  await next.close();
  const {id,revision}=await d.status();
  await assert.rejects(async()=>c.host.runtime.dispatch('document.save',{id,workspace:c.workspace.id,
    copy:'word-print-pdf',revision,name:'raw.pdf',path:folder,base64:Buffer.from('not a PDF').toString('base64')}),/请重新生成文稿的 PDF/u);
  assert.deepEqual(pdfs(folder),['selected-pages-2.pdf',leaf]);
  d.note('unchanged',{source:stable,occupied:sentinel,custom:directoryProof(expected)});
  await d.finish('P017');
}
