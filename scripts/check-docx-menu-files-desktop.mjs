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
// File commands stay bound to the active document, even if the ribbon's
// Layout tab has never been opened.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,readdirSync,renameSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {strFromU8,unzipSync} from 'fflate';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {setup} from './check-docx-status-reading-desktop.mjs';
import {checkPassword} from './check-docx-file-safety-desktop.mjs';
import {book,mixed,sha} from './check-docx-story-paper-desktop.mjs';
export {book,mixed};
const screen='.word-print-preview[open] ';
const action=title=>'button[aria-label="'+title+'"]';
export async function checkNativeFile(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  await runNativeMenu(c,key,async(press,rows,send)=>{
    const id=key.slice(10);
    const file=label=>press('文件',label);
    if(id==='Password')return checkPassword(c,()=>file('文件加密…'));
    const t=await setup(c,id==='Setup'?mixed[0]:book[0],key);
    await t.focus();
    if(id==='Title')return title(c,t,file);
    if(id==='Setup')return page(c,t,file);
    await output(c,t,file,id,send);
  });
}
async function title(c,t,file){
  const title='.word-file-details[open] ',field=title+'input[aria-label="标题"]';
  const path=join(c.project,book[0]),input=readFileSync(path);
  const name='交接复核 & 抄录 24',original='北湾观测站运行手册';
  const metadata=async()=>(await c.host.runtime.dispatch('document.preview',{id:await c.activeDocument()})).content.wordPackage.properties.core;
  const initial=await metadata();assert.equal(initial.title,original);
  const inspect=async revision=>{
    await file('属性…');await t.d.observe(field);
    await t.d.observe(title+'[data-word-file-bytes="'+input.length+'"]');
    const contents=await t.property(title,'innerText'),value=await t.property(field,'value');
    t.log('summary-'+revision,{value,contents,bytes:input.length});
    for(const text of [book[0],'摘要',initial.subject])assert.ok(contents.includes(text),text);
    assert.equal(value,original);await t.shot('summary-'+revision);
    await t.click(field);await c.call('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',modifiers:4,commands:['selectAll']});
    await c.call('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',modifiers:4});
    await c.call('Input.insertText',{text:name});
    assert.equal(await t.property(field,'value'),name);
  };
  await inspect(1);await t.click(title+action('取消'));
  assert.deepEqual(await metadata(),initial);assert.deepEqual(readFileSync(path),input);
  assert.equal((await t.d.status()).cursor,0);
  await inspect(2);await t.click(title+action('确定'));await t.wait(1);
  const after=await metadata();t.log('edited',{after});
  assert.equal(after.title,name);assert.equal(after.subject,initial.subject);assert.deepEqual(readFileSync(path),input);
  await t.d.history('撤销');await t.wait(0);assert.deepEqual(await metadata(),initial);
  t.log('undo',{title:initial.title});await t.d.history('重做');await t.wait(1);
  assert.deepEqual(await metadata(),after);t.log('redo',{title:name});
  const {zip}=await t.cold('summary',w=>w.blocks.map(b=>b.text));
  assert.equal((await metadata()).title,name);
  assert.ok(strFromU8(zip['docProps/core.xml']).includes('交接复核 &amp; 抄录 24'));
  assert.deepEqual(zip['word/document.xml'],unzipSync(input)['word/document.xml']);
  t.log('compiled',{word:sha(zip['word/document.xml']),properties:sha(zip['docProps/core.xml'])});
  c.passed('UI-N026');
}
async function page(c,t,file){
  const root='dialog.word-settings[open] ',direction=root+'[name=orientation]';
  const sections=w=>w.sections.map(s=>s.pageLayout);
  const original=sections(t.word);assert.equal(original.length,3);
  const pages=async()=>c.evaluate("Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),n=>[n.offsetWidth,n.offsetHeight,n.dataset.wordSection,n.textContent])");
  const before=await pages();
  const open=async stage=>{
    await file('页面设置…');await t.d.observe(direction);
    const state=await c.evaluate(`Object.fromEntries(Array.from(document.querySelectorAll('dialog.word-settings[open] [name]'),n=>[n.name,n.value]))`);
    t.log(stage,{state});await t.shot(stage);
    assert.equal(state.orientation,'portrait');assert.equal(state.scope,'one');
    assert.equal(state.paperSize,'21.59/27.94');
    for(const [key,twip] of Object.entries({top:1123,bottom:979,left:1224,right:1224}))
      assert.ok(Math.abs(Number(state[key])-twip*2.54/1440)<.01,key);
    await c.valueOf(direction,'landscape');await t.idle();await t.shot(stage+'-landscape');
  };
  await open('cancel');await t.d.press('Escape','Escape',27);await t.idle();
  assert.equal((await t.d.status()).cursor,0);assert.deepEqual(sections(await t.d.word()),original);assert.deepEqual(await pages(),before);
  await open('apply');
  const result=sections(await t.step('first-section',()=>t.click(root+'button[type=submit]'),sections));
  assert.deepEqual(result.slice(1),original.slice(1));assert.equal(result[0].orientation,'landscape');
  const after=await pages();t.log('reflow',{before,after});
  assert.ok(before[0][0]<before[0][1]);assert.ok(after[0][0]>after[0][1]);
  assert.deepEqual(after.filter(p=>p[2]!==after[0][2]),before.filter(p=>p[2]!==before[0][2]));
  await t.cold('paper',sections);c.passed('UI-N021');
}
async function output(c,t,file,id,send){
  const {d}=t,doc=await c.activeDocument(),original=await d.status();
  const input=join(c.project,book[0]),disk=sha(readFileSync(input));
  const title=t.word.blocks[0],p='.document-body .office-page p[data-paragraph="'+title.id+'"]';
  const pages=screen+'.word-print-sheets .word-print-paper';
  const number=screen+'.word-print-navigation .page-controls input[type=number]';
  const field=name=>screen+'[data-word-print-'+name+']';
  const scope=field('scope'),zoom=field('zoom');
  const acquire=async(count,label)=>{
    await c.until(()=>c.evaluate('document.querySelectorAll('+JSON.stringify(pages)+').length==='+count),'ready '+count+' sheets');
    await t.idle();
    const state=await c.evaluate(`(()=>{
      const root=document.querySelector('.word-print-preview[open]'),pick=s=>root.querySelector(s);
      const sides=Array.from(document.querySelectorAll(${JSON.stringify(pages)}),n=>({
        page:n.dataset.wordPrintPage,label:n.dataset.wordPrintLabel,width:n.offsetWidth,height:n.offsetHeight,
        header:n.querySelector('header')?.textContent??'',footer:n.querySelector('footer')?.textContent??'',
        text:n.textContent.slice(0,110)
      }));
      return {title:root.ariaLabel,scope:pick('[data-word-print-scope]').value,size:pick('[data-word-print-size]')?.value,
        orientation:pick('.word-print-orientation')?.textContent,zoom:pick('[data-word-print-zoom]').value,
        status:pick('.word-print-status')?.textContent,page:document.querySelector(${JSON.stringify(number)})?.value,sides};
    })()`);
    t.log(label,state);await t.shot(label);return state;
  };
  const ready=async mode=>{
    if(mode==='command')await send('print/keyboard');
    else await file({Print:'打印',Preview:'打印预览',Pdf:'导出 PDF',Images:'导出页面图片'}[mode]);
    const state=await acquire(6,'open-'+mode);
    assert.deepEqual(state.sides.map(s=>s.page),['1','2','3','4','5','6']);
    assert.equal(state.scope,'all');assert.equal(state.page,'1');
    return state;
  };
  const close=async()=>{
    await t.click(screen+action('关闭'));await t.idle();
    assert.equal(await c.activeDocument(),doc);assert.equal((await d.status()).revision,original.revision);
    assert.equal(sha(readFileSync(input)),disk);
    assert.ok(await c.evaluate("!!document.querySelector('.document-body p[data-word-paper-text]')"));
  };
  if(id==='Preview'){
    await d.select(p,p,2,5);const before=await t.read('selection');
    const a=await ready(id);assert.match(a.title,/打印预览/);
    assert.ok(a.sides.every(s=>!s.header&&s.footer.includes(s.label)));
    await c.valueOf(number,'2');await c.valueOf(zoom,'110');await t.idle();
    const b=await acquire(6,'next');assert.equal(b.page,'2');assert.match(b.zoom,/110/);
    assert.ok(b.sides[1].text.includes('设备交接'));
    await close();const returned=await t.read('returned');
    assert.equal(returned.at,before.at);assert.equal(returned.selected,before.selected);
    assert.equal(returned.scroll,before.scroll);assert.equal(returned.page,before.page);
  }else if(id==='Print'){
    const menu=await ready('Print');assert.equal(menu.title,'打印');await close();
    const command=await ready('command');assert.deepEqual(command,menu);
    await close();t.log('canceled-both',{sent:false});
  }else{
    const all=await ready(id),pdf=id==='Pdf';
    assert.ok(all.sides[0].text.includes('北湾观测站运行手册')&&all.sides[1].text.includes('设备交接'));
    const request=async(s,value)=>c.evaluate(`(()=>{
      const field=document.querySelector(${JSON.stringify(s)});
      field.value=${JSON.stringify(value)};field.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
    if(pdf)await request(screen+'[data-word-pdf-to]','2');
    else {await c.valueOf(scope,'range');await request(field('range'),'1-2')}
    const state=await acquire(2,'pair');assert.equal(state.scope,pdf?'between':'range');
    assert.deepEqual(state.sides,all.sides.slice(0,2));
    const select=field('export-'+(pdf?'pdf':'images'))+':enabled';
    await d.observe(select);
    const dest=c.savedChecklistSamples;
    const take=async(ext,label)=>{
      const before=new Set(readdirSync(dest));
      await t.click(select);
      const name=await c.until(()=>readdirSync(dest).find(n=>!before.has(n)&&n.endsWith(ext)),'file saved '+label);
      const bytes=readFileSync(join(dest,name));
      const archived=ext==='.png'?label+'-'+name:name;
      if(archived!==name)renameSync(join(dest,name),join(dest,archived));
      t.log(label,{name,archived,digest:sha(bytes),size:bytes.length});return bytes;
    };
    await c.call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dest});
    try{
      if(pdf)await verifyPDF(t,await take('.pdf','pdf'));
      else{
        const files=unzipSync(await take('.zip','images'));
        assert.deepEqual(Object.keys(files),['page-001.png','page-002.png']);
        const {createCanvas,loadImage}=await import('@napi-rs/canvas');
        const samples=[],proofFiles=[];
        for(const [i,key] of Object.keys(files).entries()){
          const pixels=Buffer.from(files[key]),image=await loadImage(pixels);
          writeFileSync(join(dest,key),pixels);
          const ctx=createCanvas(image.width,image.height).getContext('2d');
          ctx.drawImage(image,0,0);
          const raw=ctx.getImageData(0,0,image.width,image.height);
          let ink=0;for(let j=0;j<raw.data.length;j+=4)if(raw.data[j]<145&&raw.data[j+3]>200)ink++;
          const data={width:image.width,height:image.height,ink,hash:sha(raw.data)};samples.push(data);t.log(key,data);
          assert.ok(ink>1000&&image.width>1000&&image.height>1200);
          assert.ok(Math.abs(image.width/image.height-8.5/11)<.005);
          await request(field('range'),String(i+1));await acquire(1,'single-'+i);await d.observe(select);
          const isolated=await loadImage(await take('.png','page-'+(i+1)));
          ctx.clearRect(0,0,image.width,image.height);ctx.drawImage(isolated,0,0);
          const single=ctx.getImageData(0,0,image.width,image.height);
          // Rendering a page without its neighbours can change glyph-edge
          // coverage. Preserve the raw differences and verify every changed
          // channel against the same local edge in both directions.
          const comparison=comparePrint(raw,single);
          t.log('compare-'+(i+1),comparison);
          proofFiles.push(join(dest,key),join(dest,'page-'+(i+1)+'-'+book[0].replace(/\.docx$/u,'-page-001.png')));
          assert.equal(comparison.darkLightFlips,0);
          assert.ok(comparison.equalPixels>0.999);
        }
        assert.notEqual(samples[0].hash,samples[1].hash);
        // Test clarity and order directly with the system's local recognizer.
        // Do not give it any PDF text or data from the document model.
        const recognized=execFileSync('swift',['scripts/check-docx-page-ocr.swift',...proofFiles],{encoding:'utf8'})
          .trim().split('\n').map(line=>JSON.parse(line));
        t.log('recognition',{recognized});
        assert.equal(recognized.length,4);
        for(let i=0;i<2;i++){
          const pair=recognized[2*i],single=recognized[2*i+1];
          const words=rows=>rows.map(row=>row.text);
          assert.deepEqual(words(pair),words(single));
          assert.equal(pair[0].text,i===0?'北湾观测站运行手册':'设备交接');
          assert.ok(pair.at(-1).text.endsWith(String(i+1)));
          assert.ok(pair[1].text.includes(i===0?'用于验证完整文档浏览与原生编辑':'接班后先核对站点编号'));
          assert.ok(pair[1].score>.9);
        }
      }
    }finally{await c.call('Page.setDownloadBehavior',{behavior:'default'})}
    await close();
  }
  await t.finish();c.passed('UI-N0'+({Preview:22,Print:23,Pdf:24,Images:25}[id]));
}
async function verifyPDF(t,bytes){
  assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
  const {getDocument}=await import('pdfjs-dist/legacy/build/pdf.mjs');
  const task=getDocument({data:new Uint8Array(bytes),useSystemFonts:true,isEvalSupported:false});
  try{
    const doc=await task.promise;assert.equal(doc.numPages,2);
    const pages=[];
    for(let i=1;i<=2;i++){
      const page=await doc.getPage(i),text=(await page.getTextContent()).items.map(i=>i.str).join('').replace(/\s+/gu,'');
      pages.push({number:i,text,box:page.view});
      assert.ok(Math.abs(page.view[2]-612)<2&&Math.abs(page.view[3]-792)<2);
    }
    t.log('read-pdf',{pages});
    assert.ok(pages[0].text.includes('北湾观测站运行手册')&&!pages[0].text.includes('设备交接'));
    assert.ok(pages[1].text.includes('设备交接')&&!pages[1].text.includes('北湾观测站运行手册'));
  }finally{await task.destroy()}
}

function comparePrint(pair,single){
  const {width,height}=pair;
  assert.deepEqual([single.width,single.height],[width,height]);
  const local=(pixels,x,y,k,v)=>{
    let low=255,high=0;
    for(let j=Math.max(0,y-1);j<=Math.min(height-1,y+1);j++)
      for(let i=Math.max(0,x-1);i<=Math.min(width-1,x+1);i++){
        const n=pixels[(j*width+i)*4+k];low=Math.min(low,n);high=Math.max(high,n);
      }
    return v>=low-1&&v<=high+1;
  };
  let unmatched=0,darkLightFlips=0,max=0,different=0;
  for(let i=0;i<width*height;i++){
    let equal=true;
    for(let k=0;k<4;k++){
      const a=pair.data[i*4+k],b=single.data[i*4+k];
      if(a===b)continue;
      equal=false;
      max=Math.max(max,Math.abs(a-b));
      if(Math.max(a,b)>220&&Math.min(a,b)<120)darkLightFlips++;
      const x=i%width,y=Math.floor(i/width);
      if(!local(pair.data,x,y,k,b)||!local(single.data,x,y,k,a))unmatched++;
    }
    if(!equal)different++;
  }
  return {unmatched,darkLightFlips,max,different,equalPixels:1-different/(width*height),single:sha(single.data)};
}
