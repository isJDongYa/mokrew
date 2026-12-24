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
import {basename,dirname,join} from 'node:path';
import {chmodSync,copyFileSync,existsSync,mkdirSync,readFileSync,statSync,writeFileSync} from 'node:fs';
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {book,mixed,open,q,ribbon,sha} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

const handbook=book[0],sections=mixed[0],tables='docx-03-repeated-table-headers.docx';
const contents='docx-51-heading-contents.docx',controls='docx-06-content-controls.docx';
export const files=[handbook,sections,tables,contents,controls];
const modal='dialog.word-document-output[open]';
const row=n=>modal+' .word-output-row:nth-child('+n+')';
const button=(label,parent=modal)=>parent+' button[aria-label='+q(label)+']';
const control=(label,parent=modal)=>parent+' [aria-label='+q(label)+']';
const start=mode=>button(mode==='merge'?'开始合并':'开始拆分');
const result=modal+' .word-output-result';
const doc='word/document.xml';
const hash=path=>sha(readFileSync(path));
const xmlOf=path=>strFromU8(unzipSync(readFileSync(path))[doc]);
const paper='.document-body .office-page[data-document-page]';
const active=name=>'.tab[data-active=true] button[aria-label='+q(name)+']';
const pageText=pages=>pages.map(page=>page.items.map(p=>p.text).filter(Boolean));
const choices=modal+' .word-output-options';
function inspect(css){
  const n=document.querySelector(css),mode=n.dataset.mode;
  const control=label=>n.querySelector('[aria-label="'+label+'"]');
  const rows=[...n.querySelectorAll('.word-output-row')].map(row=>{
    const [check,a,b]=row.querySelectorAll('input'),fn=row.querySelector('.word-output-filename');
    return {selected:check.checked,name:fn.querySelector('strong').textContent,path:fn.title,
      folder:fn.querySelector('small')?.textContent,pages:Number(fn.nextElementSibling.textContent),
      from:a.value,to:b.value,disabled:a.disabled,error:row.querySelector('.word-output-issue').textContent,
      up:row.querySelector('[aria-label="上移"]')?.disabled,down:row.querySelector('[aria-label="下移"]')?.disabled};
  });
  const text=sel=>n.querySelector(sel).textContent,progress=n.querySelector('progress');
  return {mode,rows,all:control('全选').checked,mixed:control('全选').indeterminate,
    count:text('.word-output-count'),hint:text('.word-output-hint'),status:text('.word-output-status'),
    method:control('拆分方式')?.value,pages:control('每份页数')?.value,name:control('输出名称')?.value,
    extension:n.querySelector('.word-output-extension')?.textContent,
    destination:control('输出目录').value,folder:text('.word-output-path'),timeout:control('超时（分钟）').value,
    showFile:control('完成后打开文件')?.checked,showFolder:control('完成后打开目录').checked,
    canStart:control(mode==='merge'?'开始合并':'开始拆分').matches(':enabled'),
    busy:!control('取消任务').hidden,retry:!control('重试未完成项').hidden,
    progress:[progress.value,progress.max],error:text(':scope > .word-settings-error'),
    paths:[...n.querySelectorAll('.word-output-result > span')].map(a=>a.textContent),
    failures:[...n.querySelectorAll('.word-output-result.word-settings-error')].map(a=>a.textContent)};
}

async function session(c,key,source=handbook){
  const original=assertTestCopy(c.project,source);
  const t=await open(c,source,key),{d,click,idle,log}=t;
  const before=await d.status(),inputs=new Map(files.map(name=>[join(c.project,name),hash(join(c.project,name))]));
  const seen=new Set();
  const shot=async phase=>{
    assert.ok(!seen.has(phase),phase);seen.add(phase);await idle();await c.shot(key+'-'+phase);
  };
  const unchanged=async(mark,paper=true)=>{
    const hashes=[...inputs].map(([path,digest])=>{
      assert.equal(hash(path),digest);
      return {path,digest};
    });
    assert.equal(original.check(),original.hash);
    if(paper){
      const current=await d.status();
      for(const k of ['id','revision','dirty','cursor'])assert.equal(current[k],before[k]);
      assert.deepEqual((await d.word()).blocks,t.word.blocks);
    }
    log(mark,{hashes});
  };
  const state=async label=>{
    const info=await c.evaluate('('+inspect+')('+q(modal)+')');
    if(label)log(label,{info});return info;
  };
  const wait=async label=>{
    await c.until(()=>c.evaluate('!!document.querySelector('+q(modal+' fieldset:enabled')+')'),label);
    await idle();return state(label);
  };
  const esc=async()=>{await d.press('Escape','Escape',27);await idle()};
  const launch=async(mode='split')=>{
    const tools=ribbon+' [data-office-tab=tools]';
    if(!await c.evaluate('document.querySelector('+q(tools)+').ariaSelected==="true"'))await click(tools);
    await clickWordRibbon(c,'button[aria-label="文档拆分合并"]:enabled');
    const menu='.menu [role=menuitem]';
    await d.observe(menu+'[aria-label="文档拆分"]');
    assert.deepEqual(await c.evaluate('Array.from(document.querySelectorAll('+q(menu)+'),m=>m.ariaLabel)'),['文档拆分','文档合并']);
    if(!seen.has('menu'))await shot('menu');
    await click(menu+'[aria-label="'+(mode==='split'?'文档拆分':'文档合并')+'"]');
    const loaded=await wait('open-'+mode);assert.equal(loaded.mode,mode);
    if(mode==='split'){assert.equal(loaded.rows.length,1);assert.equal(loaded.rows[0].name,source)}
    else{assert.equal(loaded.rows.length,0);assert.ok(!loaded.canStart)}
    return loaded;
  };
  const close=async()=>{
    await click(button('关闭'));await c.until(()=>c.evaluate('!document.querySelector('+q(modal)+')'),'output closed');await idle();
  };
  const fill=async(label,value,n)=>{
    const sel=control(label,n?row(n):modal);
    await d.observe(sel+':enabled');
    if(label==='输出名称'){
      await c.evaluate('(()=>{const n=document.querySelector('+q(sel)+');n.focus();n.select()})()');
      await c.call('Input.insertText',{text:String(value)});
    }else await c.valueOf(sel,String(value));
    await idle();
    assert.equal(await c.evaluate('document.querySelector('+q(sel)+').value'),String(value));
    return state();
  };
  const picker=async(directory,names,cancel=false)=>{
    await click(button(names?'添加文件':'选择目录'));
    await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'local path picker');
    await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+q(directory)+';t.form.requestSubmit()})()');
    await c.waitForFolder(directory);
    if(cancel)await esc();
    else{
      for(const [index,name] of (names??[]).entries()){
        const path=join(directory,name);
        await c.until(()=>c.evaluate('Boolean('+c.pickerRow(path)+')'),'picker row '+path);
        await c.evaluate(c.pickerRow(path)+'.dispatchEvent(new MouseEvent("click",{bubbles:true,metaKey:'+Boolean(index)+'}))');
        assert.ok(await c.evaluate(c.pickerRow(path)+'.ariaSelected==="true"'));
      }
      await click('.path-picker[open] .path-picker-accept:enabled');
    }
    await c.until(()=>c.evaluate('!'+c.pathPicker),'path picker closed');return wait(cancel?'cancel-picker':'picked');
  };
  const saveResults=paths=>paths.map(path=>{
    const bytes=readFileSync(path);assert.ok(unzipSync(bytes)[doc]);
    const name=basename(path);copyFileSync(path,join(c.savedChecklistSamples,name));
    return {name,path,sha256:sha(bytes)};
  });
  const run=async(mode='split',expected=1,phase='done',retry=false)=>{
    const initial=await state();
    await click(retry?button('重试未完成项'):start(mode)+':enabled');
    await c.until(async()=>{const now=await state();return !now.busy&&!!now.status},'finish '+phase,120000);
    const info=await state(phase);await shot(phase);
    assert.deepEqual(info.failures,initial.failures);assert.ok(!info.retry);
    assert.match(info.status,/已完成/u);assert.deepEqual(info.progress,[expected,expected]);
    const paths=info.paths.slice(initial.paths.length);assert.equal(paths.length,expected);
    assert.equal(new Set(paths).size,expected);log(phase+' files',{outputs:saveResults(paths)});
    await unchanged(phase+' sources');return paths;
  };
  const output=async(path,label)=>{
    assert.equal(dirname(path),c.project);
    await c.toggleMax(false);await d.scenario(basename(path));await idle();
    await d.observe(paper+' p[data-word-paper-text]');
    const w=await d.word(),pages=await t.test.pages(label);
    const status=await d.status();assert.notEqual(status.id,before.id);assert.ok(!status.dirty);
    log('opened '+label,{name:basename(path),id:status.id,pages:pages.length,sections:w.sections.length});
    await shot(label);return {w,pages};
  };
  return {...t,shot,unchanged,state,wait,esc,launch,close,fill,picker,run,output,inputs,saveResults};
}

export async function outputQueue(c){
  const s=await session(c,'outputQueue');
  const {launch,state,fill,click,picker,close,unchanged,shot}=s;
  const first=await launch();await shot('current');
  assert.deepEqual([first.rows[0].selected,first.rows[0].pages,first.rows[0].from,first.rows[0].to],[true,6,'1','6']);
  assert.equal(first.method,'fixed');assert.equal(first.pages,'1');
  assert.equal(first.timeout,'30');assert.equal(first.showFolder,false);assert.ok(first.canStart);
  await fill('起始页',4,1);
  const reversed=await fill('结束页',2,1);
  assert.match(reversed.rows[0].error,/起始页/u);assert.ok(!reversed.canStart);
  await shot('reversed');
  const outside=await fill('结束页',7,1);
  assert.match(outside.rows[0].error,/1 至 6/u);assert.ok(!outside.canStart);
  await shot('outside');
  await fill('结束页',6,1);
  const dir=join(c.project,'files'),duplicate=join(dir,handbook);
  copyFileSync(join(c.project,handbook),duplicate);s.inputs.set(duplicate,hash(duplicate));
  const pair=await picker(dir,[handbook]);await shot('same-name');
  assert.deepEqual(pair.rows.map(r=>r.path),[join(c.project,handbook),duplicate]);
  assert.notEqual(pair.rows[0].folder,pair.rows[1].folder);
  assert.deepEqual(pair.rows.map(r=>r.name),[handbook,handbook]);assert.ok(pair.all&&pair.canStart);
  assert.match(pair.count,/2 \/ 2 份 · 9 页/u);
  const bad=await fill('起始页',0,2);
  assert.equal(bad.rows[0].error,'');assert.match(bad.rows[1].error,/1 至 6/u);
  await shot('second-row');
  await click(row(2)+' input[type=checkbox]');
  const one=await state('one');assert.ok(one.mixed&&!one.all&&one.canStart);assert.match(one.count,/1 \/ 2 份 · 3 页/u);
  await click(control('全选'));assert.ok((await state()).all);
  await fill('起始页',1,2);
  await click(button('移除',row(1)));assert.equal((await state()).rows[0].path,duplicate);
  await click(button('清除选中'));const empty=await state('empty');
  assert.equal(empty.rows.length,0);assert.ok(!empty.canStart);await shot('empty');
  await click(button('添加当前稿'));await s.wait('current-again');
  const original=await picker(dir,undefined,true);assert.equal(original.destination,'source');
  await fill('超时（分钟）',15);await click(control('完成后打开目录'));
  await close();await unchanged('after cancel');
  const reopened=await launch();assert.equal(reopened.timeout,'30');assert.ok(!reopened.showFolder);
  await shot('cancelled-options');await close();
  const merge=await launch('merge');await shot('empty-merge');
  assert.equal(merge.timeout,'30');assert.ok(merge.showFile&&!merge.showFolder);
  await click(button('添加当前稿'));
  const single=await s.wait('one-merge');
  assert.equal(single.rows[0].pages,6);assert.ok(!single.canStart);await shot('single-merge');
  const ready=await picker(c.project,[sections]);assert.ok(ready.canStart);await shot('pair-merge');
  await click(button('移除',row(2)));assert.ok(!(await state('single-again')).canStart);
  await close();await unchanged('queue');
  c.passed('UI-V004','UI-V010','UI-V015','UI-V019');
}

export async function outputPages(c){
  const s=await session(c,'outputPages');
  const pages=await s.test.pages('all');
  assert.equal(pages.length,6);
  const {launch,shot,run,close,fill,unchanged}=s;
  await launch();await fill('超时（分钟）',8);
  const plan=await fill('每份页数',4);
  assert.match(plan.hint,/2 份.*1–4.*5–6/u);await shot('four');
  const paths=await run('split',2);
  assert.deepEqual(paths.map(path=>basename(path)),['1-4','5-6'].map(tag=>handbook.replace('.docx','-'+tag+'.docx')));
  await close();
  const saved=await launch();assert.equal(saved.timeout,'8');assert.ok(!saved.showFolder);
  assert.equal(saved.pages,'1');await shot('confirmed-settings');await close();
  const merged=await launch('merge');assert.equal(merged.timeout,'30');assert.ok(merged.showFile&&!merged.showFolder);
  await close();
  const first=await s.output(paths[0],'first'),last=await s.output(paths[1],'last');
  assert.deepEqual([first.pages.length,last.pages.length],[4,2]);
  assert.deepEqual([...pageText(first.pages),...pageText(last.pages)],pageText(pages));
  const original=s.word.footnotes.find(note=>note.id==='1');
  const refs=w=>w.blocks.flatMap(p=>p.runs?.filter(r=>r.noteReference).map(r=>r.noteReference.noteId)??[]);
  const notes=refs(last.w);
  assert.deepEqual(refs(first.w),[]);assert.equal(notes.length,1);
  assert.equal(last.w.footnotes.find(note=>note.id===notes[0]).text,original.text);
  assert.match(xmlOf(paths[1]),/<w:footnoteReference\b/u);
  assert.doesNotMatch(xmlOf(paths[0]),/<w:footnoteReference\b/u);
  s.log('footnotes',{refs:notes,text:original.text});await unchanged('checked',false);
  c.passed('UI-V017','UI-V011-D008');
}

export async function outputRanges(c){
  const s=await session(c,'outputRanges');
  const {launch,fill,shot,run,close}=s;
  const pages=pageText(await s.test.pages('all'));assert.equal(pages.length,6);
  await launch();
  const ranges=await fill('拆分方式','ranges');
  assert.ok(!ranges.canStart);assert.match(ranges.rows[0].error,/页码/u);
  for(const [value,word,tag] of [['2-4,4-5','重叠','boundary'],['6，2，6','重叠','duplicate'],['1,,5','填写','gap'],['8','范围','outside']]){
    const error=await fill('页面范围',value);
    assert.ok(!error.canStart);assert.ok(error.rows[0].error.includes(word));await shot(tag);
  }
  const expected=await fill('页面范围','5-6，1,3-4');
  assert.match(expected.hint,/3 份.*5–6.*1.*3–4/u);await shot('ranges');
  const paths=await run('split',3,'segments');
  await fill('拆分方式','parts');
  const overflow=await fill('文档个数',7);assert.ok(!overflow.canStart);assert.match(overflow.rows[0].error,/超过/u);
  await shot('overflow');
  const even=await fill('文档个数',4);assert.match(even.hint,/4 份.*1–2.*3–4.*5.*6/u);
  await shot('four-files');
  const parts=await run('split',4,'parts');await close();
  assert.equal(new Set([...paths,...parts]).size,7);
  const spans=[[5,6],[1,1],[3,4],[1,2],[3,4],[5,5],[6,6]];
  const all=[];
  for(const [i,path] of [...paths,...parts].entries()){
    const [a,b]=spans[i],opened=await s.output(path,'output-'+(i+1));
    const current=pageText(opened.pages);
    assert.deepEqual(current,pages.slice(a-1,b));
    if(i>=paths.length)all.push(...current);
  }
  assert.deepEqual(all,pages);await s.unchanged('checked',false);
  c.passed('UI-V013','UI-V014');
}
export async function outputRetry(c){
  const s=await session(c,'outputRetry');
  const {launch,fill,click,shot,state,close,run,picker}=s;
  const blocked=join(c.project,'output-read-only'),folder=join(c.project,'output-custom');
  mkdirSync(blocked);mkdirSync(folder);
  const copy=join(blocked,handbook),old=join(blocked,handbook.replace('.docx','-1-2.docx'));
  copyFileSync(join(c.project,handbook),copy);copyFileSync(join(c.project,sections),old);
  for(const src of [copy,old])s.inputs.set(src,hash(src));
  await launch();await picker(blocked,[handbook]);await fill('拆分方式','ranges');await fill('页面范围','1-2');
  await shot('sources');
  try{
    chmodSync(blocked,0o500);
    await click(start('split')+':enabled');
    await c.until(async()=>{const info=await state();return !info.busy&&info.retry},'one write succeeds and one fails',90000);
    const partial=await state('partial');await shot('partial');
    assert.equal(partial.failures.length,1);
    assert.match(partial.failures[0],/权限|不可写|只读|拒绝|EACCES|EPERM|not writable|permission|read.only/iu);
    assert.equal(partial.paths.length,1);assert.equal(dirname(partial.paths[0]),c.project);
    assert.deepEqual(partial.progress,[2,2]);assert.match(partial.status,/1 \/ 2/u);
    s.log('first copy',{output:s.saveResults(partial.paths)});await s.unchanged('failure kept old file');
    s.inputs.set(partial.paths[0],hash(partial.paths[0]));
  }finally{chmodSync(blocked,0o700)}
  const [recovered]=await run('split',1,'retried',true);
  assert.equal(recovered,old.replace('.docx','-2.docx'));
  assert.equal((await state()).paths.length,2);
  await close();
  await launch();
  const back=await picker(folder,undefined,true);
  assert.equal(back.destination,'source');
  const picked=await picker(folder);assert.equal(picked.folder,folder);assert.equal(picked.destination,'custom');
  const stayed=await picker(blocked,undefined,true);assert.equal(stayed.folder,folder);
  await fill('每份页数',6);await shot('custom');
  const [custom]=await run('split',1,'custom-output');
  assert.equal(dirname(custom),folder);assert.ok(existsSync(custom));
  await close();await s.unchanged('completed');
  c.passed('UI-V016','UI-V018-retry');
}

export async function outputCancel(c){
  const s=await session(c,'outputCancel');
  await s.launch();
  // Stop from the visible button as soon as the first completed file is listed.
  // Never insert a delay into the writer or replace it with a simulated write.
  await c.evaluate('('+function(css){
    const dialog=document.querySelector(css),list=dialog.querySelector('.word-output-history');
    const observer=new MutationObserver(()=>{
      if(!list.querySelector('.word-output-result > span'))return;
      observer.disconnect();
      dialog.querySelector('[aria-label="取消任务"]').click();
    });
    observer.observe(list,{childList:true});
  }+')('+q(modal)+')');
  await s.click(start('split')+':enabled');
  await c.until(async()=>{const info=await s.state();return !info.busy&&info.retry},'cancel after first result',90000);
  const partial=await s.state('stopped');await s.shot('stopped');
  assert.match(partial.status,/已取消/u);assert.equal(partial.failures.length,0);
  assert.ok(partial.paths.length>0&&partial.paths.length<6);
  assert.equal(partial.paths.length,1);
  assert.deepEqual(readdirSync(c.project).filter(name=>name.startsWith(handbook.slice(0,-5)+'-')&&name.endsWith('.docx')),partial.paths.map(p=>basename(p)));
  assert.equal(partial.progress[1],6);assert.ok(partial.progress[0]>=partial.paths.length);
  const finished=s.saveResults(partial.paths);s.log('preserved',{finished});
  for(const {path,sha256} of finished)s.inputs.set(path,sha256);
  const rest=await s.run('split',6-partial.paths.length,'continued',true);
  assert.deepEqual([...partial.paths,...rest].map(p=>basename(p)),Array.from({length:6},(_,i)=>handbook.replace('.docx','-'+(i+1)+'.docx')));
  await s.close();await s.unchanged('done');
  c.passed('UI-V018-cancel');
}

const headerText=section=>section.headers.map(story=>[story.type,story.blocks.map(p=>p.text).join('\n')]);
const layoutOf=section=>[section.pageLayout.width,section.pageLayout.height];
const rowValues=table=>table.rows.map(row=>row.cells.map(cell=>cell.blocks.map(block=>block.text)));
const bodyText=w=>w.blocks.filter(b=>b.type==='paragraph'&&b.text?.trim()).map(b=>b.text);
async function editable(s,paragraph,label){
  const {d}=s;
  const line=paper+' p[data-paragraph="'+paragraph.id+'"]';
  await d.observe(line+'[data-word-paper-text]');
  await d.clickGlyph(line,1);await s.idle();
  await s.edit(()=>d.typing('测'));
  await d.expect(line,paragraph.text.slice(0,1)+'测'+paragraph.text.slice(1));
  await s.shot(label);await d.history('撤销');
  await d.expect(line,paragraph.text);
}

export async function outputSections(c){
  const s=await session(c,'outputSections',sections);
  const pages=await s.test.pages('all');
  assert.equal(s.word.sections.length,3);
  assert.deepEqual(s.word.sections.map(layoutOf),[[612,792],[792,612],[612,792]]);
  const marks=await c.evaluate('Array.from(document.querySelectorAll('+q(paper)+'),p=>[p.dataset.wordSection,p.querySelector("header")?.innerText])');
  s.log('source sections',{marks});
  const second=pages.findIndex(page=>page.items.some(p=>p.text==='横向设备台账'));
  assert.ok(second>0&&second<pages.length-1);
  await s.launch();await s.fill('每份页数',second+1);await s.shot('cut');
  const paths=await s.run('split',Math.ceil(pages.length/(second+1)));await s.close();
  const opened=[];
  for(const [index,path] of paths.entries())opened.push(await s.output(path,'part-'+index));
  const delivered=opened.flatMap(item=>item.w.sections);
  assert.deepEqual(delivered.map(layoutOf),s.word.sections.map(layoutOf));
  assert.deepEqual(delivered.map(headerText),s.word.sections.map(headerText));
  assert.deepEqual(opened.flatMap(item=>bodyText(item.w)),bodyText(s.word));
  const data=opened.flatMap(item=>item.w.blocks.filter(b=>b.type==='table'));
  assert.equal(data.length,1);
  assert.deepEqual(rowValues(data[0]),rowValues(s.word.blocks.find(b=>b.type==='table')));
  const title=opened.at(-1).w.blocks.find(b=>b.text==='奇数页续记');
  await editable(s,title,'editable');await s.unchanged('checked',false);
  c.passed('UI-V011-D009');
}

export async function outputTable(c){
  const s=await session(c,'outputTable',tables);
  const pages=await s.test.pages('all');
  const first=s.word.blocks.find(b=>b.type==='table'),original=rowValues(first);
  assert.equal(original.length,119);assert.ok(pages.length>=3);
  const cut=Math.ceil(pages.length/2);
  await s.launch();await s.fill('每份页数',cut);await s.shot('middle');
  const paths=await s.run('split',2);await s.close();
  const rows=[];
  for(const [index,path] of paths.entries()){
    const {w}=await s.output(path,'part-'+index),table=w.blocks.find(b=>b.type==='table');
    const data=rowValues(table);assert.ok(data.length>1);assert.deepEqual(data[0],original[0]);
    const visible=await c.evaluate('Array.from(document.querySelectorAll(".office-page > table"),t=>({header:t.rows[0].textContent,cols:t.querySelectorAll("col").length}))');
    assert.ok(visible.length&&visible.every(v=>v.cols===4&&v.header===original[0].flat().join('')));
    rows.push(...data.slice(1));s.log('rows-'+index,{rows:data.length,visible});
    await editable(s,table.rows[1].cells[0].blocks[0],'cell-'+index);
    if(index===1)assert.match(bodyText(w).at(-1),/TABLE END \/ NB-118/u);
  }
  assert.deepEqual(rows,original.slice(1));await s.unchanged('checked',false);
  c.passed('UI-V011-D010');
}

function prepare(c,s,name,source,transform){
  const parts=unzipSync(readFileSync(join(c.project,source)));
  const xml=strFromU8(parts[doc]);
  const next=transform(xml);assert.notEqual(next,xml);
  parts[doc]=strToU8(next);
  const file=join(c.project,name);
  writeFileSync(file,zipSync(parts),{flag:'wx'});
  s.inputs.set(file,hash(file));
  copyFileSync(file,join(c.savedChecklistSamples,name));
}

export async function outputHeadings(c){
  const s=await session(c,'outputHeadings');
  const intro='观测站引段保留',nested='站点交接细则',copy='station-chapters.docx',plain='station-plain.docx';
  prepare(c,s,plain,handbook,xml=>xml.replaceAll('<w:pStyle w:val="Heading1"/>',''));
  prepare(c,s,copy,handbook,xml=>xml.replace('<w:body>','<w:body><w:p><w:r><w:t>'+intro+'</w:t></w:r></w:p>')
    .replace('<w:t>数据核对</w:t>','<w:t>设备交接</w:t>')
    .replace('<w:t>设备交接</w:t></w:r></w:p>','<w:t>设备交接</w:t></w:r></w:p>'+
      '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>'+nested+'</w:t></w:r></w:p>'));
  await s.launch();await s.click(button('清除选中'));
  await s.picker(c.project,[plain]);const none=await s.fill('拆分方式','heading');
  assert.ok(!none.canStart);assert.match(none.rows[0].error,/没有标题/u);
  await s.shot('no-headings');await s.click(button('清除选中'));
  const base=await s.picker(c.project,[copy]);assert.ok(base.canStart);assert.match(base.hint,/5 份/u);
  const two=await s.fill('标题级别',2);assert.match(two.hint,/6 份/u);await s.shot('levels');
  await s.fill('标题级别',1);await s.shot('chapters');
  const paths=await s.run('split',5);await s.close();
  assert.equal(basename(paths[0]),'station-chapters-设备交接.docx');
  assert.equal(basename(paths[1]),'station-chapters-设备交接-2.docx');
  const expected=['设备交接','设备交接','巡检路线','异常复核','结案归档'];
  const all=[];
  for(const [i,path] of paths.entries()){
    const {w}=await s.output(path,'chapter-'+(i+1));
    assert.deepEqual(w.blocks.filter(p=>p.styleId==='Heading1').map(p=>p.text),[expected[i]]);
    if(!i)assert.deepEqual(bodyText(w).slice(0,5),[intro,'北湾观测站运行手册',bodyText(s.word)[1],expected[0],nested]);
    else assert.equal(bodyText(w)[0],expected[i]);
    all.push(...bodyText(w));
  }
  const paragraphs=bodyText(s.word).map(text=>text==='数据核对'?'设备交接':text);
  paragraphs.unshift(intro);paragraphs.splice(4,0,nested);
  assert.deepEqual(all,paragraphs);await s.unchanged('checked',false);
  c.passed('UI-V012-D008');
}

export async function outputSectionTitles(c){
  const s=await session(c,'outputSectionTitles',sections);
  const headings=['纵向记录','横向设备台账','奇数页续记'];
  await s.launch();const plan=await s.fill('拆分方式','heading');
  assert.match(plan.hint,/3 份/u);await s.shot('three');
  const paths=await s.run('split',3);await s.close();
  const actual=[];
  for(const [index,path] of paths.entries()){
    const {w}=await s.output(path,'section-'+(index+1));
    assert.deepEqual(w.blocks.filter(p=>p.styleId==='Heading1').map(p=>p.text),[headings[index]]);
    assert.equal(w.sections.length,1);
    const expected=s.word.sections[index];
    assert.deepEqual(layoutOf(w.sections[0]),layoutOf(expected));
    assert.deepEqual(headerText(w.sections[0]),headerText(expected));
    actual.push(...bodyText(w));
  }
  assert.deepEqual(actual,bodyText(s.word));
  await s.unchanged('checked',false);c.passed('UI-V012-D009');
}
import {readdirSync} from 'node:fs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';

async function mergeList(c,s,second){
  await s.launch('merge');
  await s.click(button('添加当前稿'));
  const single=await s.wait('current-merge');assert.ok(!single.canStart);
  const pair=await s.picker(c.project,[second]);
  assert.ok(pair.canStart);assert.deepEqual(pair.rows.map(r=>r.name),[handbook,second]);
  assert.equal(pair.name,basename(handbook,'.docx'));assert.equal(pair.extension,'.docx');
  return pair;
}
const inactive=async(c,s)=>{
  const info=await s.state();
  if(info.showFile)await s.click(control('完成后打开文件'));
  if(info.showFolder)await s.click(control('完成后打开目录'));
  const next=await s.state('no-auto-open');assert.ok(!next.showFile&&!next.showFolder);
};
async function baseline(c,name,key){
  const d=localDocxDriver(c);
  await c.resize(1790,1020);await d.scenario(name);
  await d.observe(paper+' p[data-word-paper-text]');
  const w=await d.word(),pages=await probe(c,name).pages(key);
  await c.shot(key);await c.toggleMax(false);
  return {w,pages};
}

export async function outputOrder(c){
  const other=await baseline(c,sections,'order-source');
  const s=await session(c,'outputOrder');
  const original=await s.test.pages('all');
  const pair=await mergeList(c,s,sections);
  const arrows=info=>assert.deepEqual(info.rows.map(r=>[r.up,r.down]),[[true,false],[false,true]]);
  arrows(pair);await s.shot('first-name');
  assert.equal(pair.rows[1].pages,other.pages.length);
  await s.fill('结束页',4,1);await s.fill('起始页',2,1);
  await s.fill('起始页',2,2);const cut=await s.fill('结束页',2,2);
  assert.match(cut.count,/4 页/u);
  await s.click(button('下移',row(1)));
  const reversed=await s.state('reverse');arrows(reversed);
  assert.deepEqual(reversed.rows.map(r=>[r.name,r.from,r.to]),[[sections,'2','2'],[handbook,'2','4']]);
  assert.equal(reversed.name,basename(sections,'.docx'));assert.match(reversed.count,/4 页/u);
  await s.shot('reverse');
  const invalid=await s.fill('输出名称','bad/path');assert.ok(!invalid.canStart);assert.match(invalid.error,/名称/u);
  const name='选页合并',existing=join(c.project,name+'.docx');
  copyFileSync(join(c.project,tables),existing);s.inputs.set(existing,hash(existing));
  await s.fill('输出名称',name);
  await s.click(button('上移',row(2)));
  const named=await s.state('manual');assert.equal(named.name,name);assert.equal(named.extension,'.docx');
  assert.deepEqual(named.rows.map(r=>r.name),[handbook,sections]);
  await inactive(c,s);await s.shot('named');
  const [path]=await s.run('merge');assert.equal(path,join(c.project,name+'-2.docx'));await s.close();
  const merged=await s.output(path,'selection');
  assert.equal(merged.pages.length,4);
  assert.deepEqual(pageText(merged.pages),[...pageText(original).slice(1,4),pageText(other.pages)[1]]);
  assert.deepEqual(merged.w.sections.map(layoutOf),[[612,792],[792,612]]);
  assert.equal(hash(existing),s.inputs.get(existing));
  await s.unchanged('checked',false);c.passed('UI-V020','UI-V021');
}

function resources(w,path){
  const zip=unzipSync(readFileSync(path));
  const pictures=w.blocks.flatMap(p=>p.runs?.flatMap(r=>r.image?[r.image]:[])??[]);
  const styles=new Map(w.styleSheet.styles.map(style=>[style.id,style]));
  const titles=w.blocks.filter(b=>b.styleId&&b.text?.trim()&&(b.outlineLevel<3||/^Title(?: · [a-f0-9]{8})?$/u.test(styles.get(b.styleId)?.name??'')));
  const geometry=titles.map(p=>{
    const run=p.runs.find(r=>r.text?.trim()),style=styles.get(p.styleId);
    assert.ok(style,'every styled heading resolves in the package');
    return [p.text,p.outlineLevel,run?.fontFamily,run?.fontSize,run?.color,run?.bold,style.runFormat?.fontSize];
  });
  const list=w.blocks.filter(b=>b.listType).map(b=>[b.text,b.listType,b.numberingLevel,b.listMarker?.text]);
  const notes=w.blocks.flatMap(p=>p.runs?.filter(r=>r.noteReference).map(r=>{
    const note=w.footnotes.find(n=>n.id===r.noteReference.noteId);assert.ok(note);return [p.text,note.text];
  })??[]);
  return {layout:w.sections.map(layoutOf),headers:w.sections.map(headerText),geometry,list,notes,
    images:pictures.map(pic=>{assert.ok(zip[pic.resourceId]);return [pic.width,pic.height,sha(zip[pic.resourceId])]})};
}

async function mergeWhole(c,second,key){
  const other=await baseline(c,second,key+'-source');
  const s=await session(c,key);
  const first=await s.test.pages('all');
  const a=resources(s.word,join(c.project,handbook)),b=resources(other.w,join(c.project,second));
  assert.equal(a.notes.length,1);assert.equal(a.images.length,1);assert.equal(a.list.length,3);
  assert.ok(a.geometry.length&&b.geometry.length);
  const pair=await mergeList(c,s,second);assert.deepEqual(pair.rows.map(r=>r.pages),[first.length,other.pages.length]);
  await inactive(c,s);await s.fill('输出名称',key);await s.shot('plan');
  const [path]=await s.run('merge');await s.close();
  const {w,pages}=await s.output(path,'whole');
  const delivered=resources(w,path);
  s.log('resources',{a,b,delivered,pages:pages.length});
  for(const k of ['layout','headers','geometry','list','notes','images'])assert.deepEqual(delivered[k],[...a[k],...b[k]],k);
  assert.equal(pages.length,first.length+other.pages.length);
  assert.deepEqual(pageText(pages).slice(0,first.length),pageText(first));
  if(second===sections){
    assert.deepEqual(pageText(pages).slice(first.length),pageText(other.pages));
    assert.deepEqual(bodyText(w),[...bodyText(s.word),...bodyText(other.w)]);
    const table=w.blocks.filter(b=>b.type==='table');
    assert.equal(table.length,2);
    assert.deepEqual(table.map(rowValues),[rowValues(s.word.blocks.find(b=>b.type==='table')),
      rowValues(other.w.blocks.find(b=>b.type==='table'))]);
  }else{
    assert.equal(w.contentsTables.length,1);
    const targets=['Check the tide board','Issue access permit'];
    for(const [i,text] of targets.entries()){
      const p=w.blocks.find(b=>b.text===text);
      assert.ok(p);
      const mark=w.bookmarks.find(m=>m.startParagraphId===p.id);assert.ok(mark);
      const link=paper+' a[data-word-bookmark-ref='+q(mark.name)+']';
      await s.d.observe(link);
      await c.evaluate('document.querySelector('+q(link)+').scrollIntoView({block:"center",behavior:"instant"})');
      await s.idle();await s.shot('contents-'+i);
      const point=await c.mousePoint(link);
      for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
        {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,modifiers:process.platform==='darwin'?4:2});
      const dest=await c.until(()=>c.evaluate('('+function(){
        const p=getSelection()?.focusNode?.parentElement?.closest('[data-paragraph]');
        return p&&{id:p.dataset.paragraph,page:Number(p.closest('[data-document-page]').dataset.documentPage)};
      }+')()').then(x=>x?.id===p.id&&x),'follow '+mark.name);
      assert.equal(dest.page,first.length+2+i);s.log('link-'+i,{mark,dest});await s.shot('target-'+i);
    }
  }
  await s.unchanged('checked',false);c.passed(second===sections?'UI-V022-D009':'UI-V022-D082');
}
export const outputMixed=c=>mergeWhole(c,sections,'outputMixed');
export const outputContents=c=>mergeWhole(c,contents,'outputContents');

const v024=[
  ['V024-A.docx','bc27eeb718b015912d48cea584c3ff0ee1cdf85826ff93517a6589238d21fad1','NB-024-A'],
  ['V024-B.docx','3b32deda5387dee566d92cda80e1d7b366c6137720fc3c1cedcc51b4d3bfb70a','NB-024-B'],
];
const forms=w=>w.contentControls.map(control=>[control.title,control.tag,control.type,control.text]);
const fields=station=>[['站点编号','fixture-700','plain-text',station],['复核日期','fixture-701','date','2026-11-25'],
  ['状态','fixture-702','dropdown','待检查']];
function controlCopies(c){
  const root=join(c.mediaFixture,'__echoink_document_fixtures__','docx');
  const known=readdirSync(root,{withFileTypes:true}).filter(dir=>dir.isDirectory()&&dir.name.startsWith('mokrew-ui-v024-'));
  const dir=known.find(dir=>v024.every(([name,digest])=>{
    const file=join(root,dir.name,name);return existsSync(file)&&hash(file)===digest;
  }));
  assert.ok(dir,'the registered V024-A and V024-B derivatives with their original SHA-256 values are required');
  for(const [name,digest] of v024){
    const source=join(root,dir.name,name),copy=join(c.project,name);
    assert.ok(!existsSync(copy));copyFileSync(source,copy);assert.equal(hash(copy),digest);
    assert.notEqual(statSync(source).ino,statSync(copy).ino);
    copyFileSync(copy,join(c.savedChecklistSamples,name));
  }
  return ()=>{for(const [name,digest] of v024)assert.equal(hash(join(root,dir.name,name)),digest)};
}
async function printForm(c,s,label,count){
  await s.click('.office-file-menu');await s.click('[role=menuitem][aria-label="打印预览"]');
  const view='dialog.word-print-preview[open]',pages=view+' .word-print-sheets .word-print-paper[data-word-print-page]';
  await s.d.observe(pages);await s.idle();
  const projected=await c.evaluate('Array.from(document.querySelectorAll('+q(pages)+'),p=>p.innerText)');
  assert.equal(projected.length,count);
  for(const [i,text] of projected.entries()){
    assert.ok(text.includes(count===1?label:v024[i][2]));assert.match(text,/FORM END/u);
  }
  s.log(label+' print',{projected});await s.shot('print-'+label);
  await s.esc();await c.until(()=>c.evaluate('!document.querySelector('+q(view)+')'),'dismiss print preview');
}

export async function outputControls(c){
  const verify=controlCopies(c);
  const s=await session(c,'outputControls');
  for(const [name,digest,station] of v024){
    const path=join(c.project,name);s.inputs.set(path,digest);
    const {w,pages}=await s.output(path,station);
    assert.equal(pages.length,1);assert.deepEqual(forms(w),fields(station));
    assert.deepEqual(w.contentControls.map(x=>x.id),['700','701','702']);
    await printForm(c,s,station,1);
  }
  await c.toggleMax(false);await s.d.scenario(handbook);
  await s.launch('merge');
  const pair=await s.picker(c.project,v024.map(([name])=>name));
  assert.deepEqual(pair.rows.map(r=>[r.name,r.pages]),v024.map(([name])=>[name,1]));
  await inactive(c,s);await s.fill('输出名称','V024-both');await s.shot('two-inputs');
  const [path]=await s.run('merge');await s.close();
  const {w,pages}=await s.output(path,'both');
  const first=fields('NB-024-A'),initial=[...first,...fields('NB-024-B')];
  assert.equal(pages.length,2);assert.deepEqual(forms(w),initial);
  assert.equal(new Set(w.contentControls.map(x=>x.contentControlId)).size,6);
  assert.equal(new Set(w.contentControls.map(x=>x.id)).size,6);
  assert.equal(w.sections.length,2);
  for(const [index,page] of pages.entries()){
    const text=page.items.map(item=>item.text).join('');
    assert.ok(text.includes(v024[index][2])&&!text.includes(v024[1-index][2]));
    assert.equal(text.match(/FORM END/gu)?.length,1);
  }
  await printForm(c,s,'merged',2);
  const second=w.contentControls[3];
  const target=paper+' [data-word-control-id='+q(second.contentControlId)+']';
  await s.d.clickGlyph(target,2);await s.idle();
  await s.click(ribbon+' [data-office-tab=tools]');
  await clickWordRibbon(c,'button[aria-label="开发工具"]:enabled');
  await s.d.observe(ribbon+' [data-office-tab=developer][aria-selected=true]');
  await clickWordRibbon(c,'button[aria-label="修改控件内容"]:enabled');
  const form='.form-popover form',value=control('值',form),id=control('内容控件',form);
  await s.d.observe(value);
  assert.equal(await c.evaluate('document.querySelector('+q(id)+').value'),second.contentControlId);
  assert.equal(await c.evaluate('document.querySelector('+q(value)+').value'),'NB-024-B');
  await c.valueOf(value,'NB-024-B2');await s.shot('only-second');
  await s.edit(()=>s.click(form+' button[type=submit]:enabled'));
  const after=[...first,...fields('NB-024-B2')];
  const check=async(stage,edited=true)=>{
    const word=await s.d.word();assert.deepEqual(forms(word),edited?after:initial);
    s.log(stage,{controls:forms(word),ids:word.contentControls.map(x=>x.id)});
  };
  await check('edited');await s.round(check);await c.saveDocument();
  copyFileSync(path,join(c.savedChecklistSamples,'V024-edited.docx'));
  await c.reopenSavedOffice(basename(path),'.office-page');await s.idle();await check('reopened');
  assert.equal(await c.evaluate('document.querySelectorAll('+q(paper)+').length'),2);
  await s.shot('reopened');await s.unchanged('sources',false);verify();
  c.passed('UI-V024');
}

export async function outputAuto(c){
  const s=await session(c,'outputAuto');
  await mergeList(c,s,sections);await s.fill('超时（分钟）',12);
  await s.click(control('完成后打开文件'));await s.click(control('完成后打开目录'));
  await s.fill('输出名称','open-directory');
  await s.shot('directory-selected');await s.click(start('merge')+':enabled');
  const picker='.path-picker[open][aria-label="输出目录"]';
  await c.until(()=>c.evaluate('!!document.querySelector('+q(picker)+')'),'open real destination',90000);
  await c.waitForFolder(c.project);
  const first=join(c.project,'open-directory.docx');
  assert.ok(await c.evaluate('!!'+c.pickerRow(first)));
  assert.ok(await c.evaluate('!!document.querySelector('+q(active(handbook))+')'));
  await s.shot('opened-directory');await s.esc();
  await c.until(()=>c.evaluate('!'+c.pathPicker),'close directory');
  const info=await s.state('directory-ready');assert.deepEqual(info.paths,[first]);
  s.log('directory file',{files:s.saveResults([first])});
  await s.close();
  const split=await s.launch();assert.equal(split.timeout,'30');assert.ok(!split.showFolder);await s.close();
  const pair=await mergeList(c,s,sections);
  assert.ok(!pair.showFile&&pair.showFolder);assert.equal(pair.timeout,'12');
  await s.click(control('完成后打开文件'));await s.click(control('完成后打开目录'));
  await s.fill('输出名称','open-file');await s.shot('file-selected');
  await s.click(start('merge')+':enabled');
  const name='open-file.docx';
  await c.until(()=>c.evaluate('!!document.querySelector('+q(active(name))+')'),'open actual merged DOCX',90000);
  await s.d.observe(paper);await s.idle();
  assert.ok(!await c.evaluate('!!'+c.pathPicker));
  const output=await s.d.word();
  assert.ok(bodyText(output).includes('混合纸张与分节')&&bodyText(output).includes('北湾观测站运行手册'));
  s.log('automatic file',{files:s.saveResults([join(c.project,name)]),sections:output.sections.length});
  await s.shot('opened-file');await s.unchanged('checked',false);c.passed('UI-V023');
}
