import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,mkdirSync,readdirSync,statSync} from 'node:fs';
import {join,relative} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {book,sha,q} from './check-docx-story-paper-desktop.mjs';
export {book as fixtures};
const name=book[0];
const mark=['〔稿甲〕','〔稿乙〕'];
const tag=id=>'.tab[data-document-id='+q(id)+']';
const menu='.menu[role=menu]';
const btn=(root,label)=>root+' button[aria-label='+q(label)+']';
const p='.document-body .office-page p[data-paragraph="word:para:E0000001"]';
export const checkSave=context=>check(context,false);
export const checkSaveAs=context=>check(context,true);
async function check(ctx,as){
  const d=localDocxDriver(ctx);
  const {project,mediaFixture,call,resize,evaluate,mousePoint,mouseClick,shot,activeDocument,until,host,passed,waitForFolder}=ctx;
  const src=join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const original=sha(readFileSync(src));
  const key=as?'z022':'z021';
  const report={source:original,events:[]};
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const log=(stage,extra)=>{report.events.push({stage,...extra});d.record(key,null,report)};
  const ids=[],folders=['First','Second'],files=folders.map(f=>join(project,f,name));
  const disk=()=>files.map(path=>sha(readFileSync(path)));
  const tree=()=>folders.map(f=>readdirSync(join(project,f)).sort());
  const before=unzipSync(readFileSync(src));
  for(const [i,file] of files.entries()){
    mkdirSync(join(project,folders[i]));
    copyFileSync(join(project,name),file);
    assert.notEqual(statSync(file).ino,statSync(src).ino);
  }
  const clean=tree();
  const badge=i=>tag(ids[i])+' .tab-dirty:not([hidden])';
  const visible=selector=>evaluate('!!document.querySelector('+q(selector)+')?.offsetWidth');
  const click=async selector=>{await d.observe(selector);await mouseClick(selector);await idle()};
  const show=async i=>{
    const file=files[i],row='.file-row[data-path='+q(file)+']';
    if(!await visible('.file-list'))await click('#activity [data-rail-view=files]');
    await evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}));true');
    await idle();
    if(!await visible(row))await ctx.hit(folders[i],'.file-row[aria-label='+q(folders[i])+']');
    await ctx.hit(name+' in '+folders[i],row);
    await until(async()=>await visible(p)&&(await d.status()).path===file,'opened '+folders[i]+' in tree');
    await idle();
    const id=await activeDocument();
    log('file tree',{id,relative:relative(project,file),sha:disk()[i]});
    return id;
  };
  const titles=()=>evaluate('Array.from(document.querySelectorAll(".tab[data-document-id]"),t=>[t.dataset.documentId,t.dataset.active,t.querySelector(".title").ariaLabel,t.querySelector(".tab-dirty").hidden])');
  const right=async i=>{
    const selector=tag(ids[i])+' button.title';
    const point=await mousePoint(selector);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await d.observe(btn(menu,'保存'));await idle();
    const actions=await evaluate(q(['保存','另存为'].map(label=>btn(menu,label)))+
      '.map(s=>{const {x,y,width,height}=document.querySelector(s).getBoundingClientRect();return {x,y,width,height}})');
    const [left,right]=actions;
    assert.ok(left.width>0&&right.width>0&&right.x>=left.x+left.width);
    assert.ok(Math.abs(left.y+left.height/2-right.y-right.height/2)<1);
    log('menu',{target:i,point,actions,titles:await titles()});assert.equal(await activeDocument(),ids[1]);
  };
  await resize(1690,1000);
  let initial;
  for(const i of [0,1]){
    ids[i]=await show(i);
    if(await visible('button.document-mode[aria-label="编辑"]'))await click('button.document-mode[aria-label="编辑"]');
    await d.observe('.document-ribbon:not([hidden])');
    const origin=(await d.word()).blocks[1];initial??=origin;
    assert.deepEqual(origin,initial);
    const n=origin.text.length,after=origin.text+mark[i];
    await d.clickGlyph(p,n);await d.select(p,p,n,n);await d.typing(mark[i]);await d.expect(p,after);
    await until(async()=>(await d.status()).dirty,'dirty');
    await d.roundtrip(w=>w.blocks[1].text===origin.text,w=>w.blocks[1].text===after);
    await d.observe(badge(i));log('edit',{i,after,undoRedo:true,titles:await titles()});
  }
  assert.deepEqual(disk(),[original,original]);
  await right(0);await shot(key+'-target');
  await click(btn(menu,as?'另存为':'保存'));
  if(as){
    const input=d.picker+' .path-picker-details input';
    await waitForFolder(join(project,folders[0]));
    await d.observe(input);await idle();
    assert.equal(await evaluate('document.querySelector('+q(input)+').value'),name);
    log('save as',{folder:folders[0],name});
    await shot(key+'-picker');
    await click(btn(d.picker,'取消'));
    await until(async()=>!await visible(d.picker),'close save as');
    assert.deepEqual(tree(),clean);
    assert.deepEqual(disk(),[original,original]);
    await d.observe(badge(0));
  }else{
    await until(async()=>disk()[0]!==original&&!await visible(badge(0)),'saved target tab only');
    const bytes=readFileSync(files[0]),parts=unzipSync(bytes);
    const changed=Object.keys({...before,...parts}).filter(k=>!before[k]||!parts[k]||sha(before[k])!==sha(parts[k]));
    assert.deepEqual(changed,['word/document.xml']);
    const xml=strFromU8(parts['word/document.xml']);
    assert.equal(xml.split(mark[0]).length,2);assert.ok(!xml.includes(mark[1]));
    log('saved',{sha:sha(bytes),changed});
    if(ctx.savedChecklistSamples)copyFileSync(files[0],join(ctx.savedChecklistSamples,'z021-saved.docx'));
  }
  assert.equal(await activeDocument(),ids[1]);
  await d.observe(badge(1));
  assert.equal((await d.word()).blocks[1].text,initial.text+mark[1]);assert.equal(disk()[1],original);
  for(const [i,id] of ids.entries()){
    const info=await host.runtime.dispatch('document.status',{id});
    assert.equal(info.path,files[i]);assert.equal(info.dirty,as||i===1);
    log('check',{id,relative:relative(project,info.path),dirty:info.dirty,tabs:await titles(),disk:disk()});
  }
  await shot(key+'-after');
  if(!as){
    await right(0);await click(btn(menu,'关闭'));
    await until(async()=>!await visible(tag(ids[0])),'close saved background tab');
    assert.equal(await activeDocument(),ids[1]);
    const status=await host.runtime.dispatch('document.status',{id:ids[0]});
    assert.equal(status.dirty,false);
    await host.runtime.dispatch('document.discard',{id:ids[0],revision:status.revision});
    const reopened=await show(0);assert.notEqual(reopened,ids[0]);
    const saved=(await d.word()).blocks[1];
    assert.equal(saved.text,initial.text+mark[0]);
    assert.deepEqual(saved.paragraphFormat,initial.paragraphFormat);
    assert.equal(saved.runs[0].fontSize,initial.runs[0].fontSize);
    await d.expect(p,saved.text);await d.observe(badge(1));await shot(key+'-reopened');
    log('reopen',{id:reopened,text:saved.text,format:saved.paragraphFormat,tabs:await titles()});
  }
  assert.equal(sha(readFileSync(src)),original);
  passed(as?'UI-Z022':'UI-Z021');
}
