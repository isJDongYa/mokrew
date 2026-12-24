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
// DOCX-only page story scenarios. Do not infer a rendered number from its
// XML field cache: read the painted page, then verify saved parts separately.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {open,book,mixed,tidal,page,area,field,active,ribbon,action,q,values,sha,sectionText} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {facing} from './check-docx-view-ribbon-desktop.mjs';
export {book,mixed,tidal,facing};
export const both=[...book,...mixed];
const tab=id=>ribbon+' [data-office-tab="'+id+'"]',button=name=>'button[aria-label="'+name+'"]';
const item=label=>'[role^=menuitem][aria-label="'+label+'"]',gallery='.word-number-presets',dialog='dialog.word-settings[open]';
const typeOf=name=>name===book[0]?'D008':name===mixed[0]?'D009':name===facing[0]?'D024':'D108';
const paper='.document-body .office-page[data-document-page]';
const snapshot=w=>w.sections.map(s=>({
  fields:['headers','footers'].map(kind=>(s[kind]??[]).map(src=>({variant:src.type,linked:src.inherited,path:src.partPath,
    rows:src.blocks.map(p=>[p.text,p.paragraphFormat?.alignment??null,p.runs?.filter(r=>r.field).map(r=>r.field)])}))),
  first:s.differentFirstPage??false,start:s.pageLayout?.pageNumberStart??null,width:s.pageLayout?.width,even:w.evenAndOddHeaders??false
}));
export {start as openNumberPresets};
async function start(context,name,prefix,prepare){
  const tag=prefix+'-'+typeOf(name);
  const t=await open(context,name,tag,prepare),{d,idle,log,click}=t;
  const {evaluate,until,saveDocument,reopenSavedOffice,shot,project}=context;
  const path=join(project,name);
  const trace=(label,data={})=>log(label,data);
  const tabTo=async key=>{
    if(!await evaluate('document.querySelector('+q(tab(key))+')?.ariaSelected==="true"'))await click(tab(key));
  };
  const press=async label=>{await clickWordRibbon(context,button(label)+':enabled');await idle()};
  const leave=async()=>{
    if(await evaluate('!!document.querySelector("[data-word-story-active]")')){
      await tabTo('story');await press('返回正文');
      await until(()=>evaluate('!document.querySelector("[data-word-story-active]")'),'leave story');await idle();
    }
  };
  const toBody=async(i=1)=>{
    await leave();const block=page(i)+' p[data-word-paper-text]';
    await d.observe(block);await d.clickGlyph(block,1);await idle();
  };
  const step=async(label,fn,project=snapshot,repeat=false)=>{
    const w=await d.word(),before=project(w),beforeStatus=await d.status();
    await fn();await idle();
    if(!repeat)await t.wait(beforeStatus.cursor+1);
    else await until(async()=>await evaluate('!document.querySelector(".word-number-presets")'),'preset dismissed');
    const after=project(await d.word()),status=await d.status();
    const diff=status.cursor-beforeStatus.cursor;
    trace(label,{before,after,diff,cursor:status.cursor,point:await d.cursor()});
    if(repeat)assert.deepEqual(after,before);
    else assert.notDeepEqual(after,before);
    if(diff===0&&repeat)return after;
    assert.equal(diff,1);
    await t.round(async(stage,n)=>{
      const actual=project(await d.word());
      trace(label+' '+stage,{cursor:(await d.status()).cursor,point:await d.cursor()});
      assert.deepEqual(actual,n?after:before);
    });
    return after;
  };
  const cold=async(label,project=snapshot)=>{
    const w=await d.word(),before=project(w),body=values(w),status=await d.status(),a=unzipSync(readFileSync(path));
    assert.ok(status.dirty);
    await saveDocument();
    const data=readFileSync(path),b=unzipSync(data);
    const changed=Array.from(new Set([...Object.keys(a),...Object.keys(b)])).filter(k=>!a[k]||!b[k]||sha(a[k])!==sha(b[k]));
    assert.ok(changed.length);
    assert.ok(changed.every(k=>/^(?:word\/(?:document|settings|header\d+|footer\d+)\.xml|word\/_rels\/(?:document|header\d+|footer\d+)\.xml.rels|\[Content_Types\]\.xml|word\/media\/[^/]+)$/u.test(k)),q(changed));
    await reopenSavedOffice(name,'.office-page');await idle();
    const now=await d.status(),fresh=await d.word();
    assert.notEqual(status.id,now.id);assert.equal(now.dirty,false);
    if(context.savedChecklistSamples&&/^[a-z0-9_-]+$/iu.test(label))
      writeFileSync(join(context.savedChecklistSamples,tag+'-'+label+'.docx'),data);
    trace(label+' cold open',{output:sha(data),changed,after:project(fresh)});
    assert.deepEqual(project(fresh),before);assert.deepEqual(values(fresh),body);
    assert.equal(sha(readFileSync(join(context.mediaFixture,'__echoink_document_fixtures__','docx',name))),t.report.source);
    d.record(tag+'-output',name,{digest:sha(data)});
    await shot(tag+'-'+label+'-saved');
    return b;
  };
  const resume=async()=>{
    await click('button.document-mode[aria-label="编辑"]');await d.observe(ribbon);await idle();
  };
  const frame=async(side='footer',root=paper)=>evaluate('('+function(selector,kind){
    return [...document.querySelectorAll(selector)].map((p,index)=>{
      const region=p.querySelector(':scope > '+kind+'.word-page-story');
      const info=key=>[...(region?.querySelectorAll('[data-word-page-field="'+key+'"]')??[])].map(f=>{
        const line=f.closest('p'),bounds=line.getBoundingClientRect(),rect=f.getBoundingClientRect();
        const range=new Range();range.selectNodeContents(line);
        const text=range.getBoundingClientRect();
        return {value:f.textContent,left:text.left-bounds.left,right:bounds.right-text.right,
          fieldLeft:rect.left-bounds.left,fieldRight:bounds.right-rect.right,top:rect.top-p.getBoundingClientRect().top};
      });
      return {index:index+1,section:p.dataset.wordSection,variant:region?.dataset.wordStoryType,
        lines:[...(region?.querySelectorAll('p')??[])].map(b=>b.textContent),page:info('PAGE'),total:info('NUMPAGES'),
        width:p.getBoundingClientRect().width,x:p.getBoundingClientRect().x};
    });
  }+')('+q(root)+','+q(side)+')');
  const inspect=async(side,position,i=1,entry='insert')=>{
    if(entry!=='story')await toBody(i);await tabTo(entry);await press('页码预设');await d.observe(gallery);
    const data=await evaluate('Array.from(document.querySelectorAll(".word-number-presets [data-position]"),b=>[b.dataset.story,b.dataset.position,b.ariaPressed,Array.from(b.querySelectorAll(".word-number-preview>span>span"),s=>s.style.textAlign)])');
    assert.equal(data.length,10);trace('gallery '+entry,{data});
    const choice=gallery+' [data-story='+side+'][data-position='+position+']';
    const selected=data.filter(r=>r[2]==='true').map(r=>r[0]+' '+r[1]);
    return {choice,selected,data};
  };
  const verify=async(side,position,label,root=paper)=>{
    const rows=await frame(side,root);
    if(label==='spread'){
      const turn=async i=>{
        await context.valueOf('.page-controls input[type=number]',String(i));
        await until(()=>evaluate('document.querySelector('+q(page(i))+').getBoundingClientRect().width>0'),'show spread '+i);await idle();
      };
      for(let i=1;i<=rows.length;i+=2){
        await turn(i);const pair=(await frame(side,root)).filter(r=>r.width>0);
        assert.deepEqual(pair.map(r=>r.index),i===rows.length?[i]:[i,i+1]);rows.splice(i-1,pair.length,...pair);
        await shot(tag+'-spread-'+side+'-'+position+'-'+i);
      }
      await turn(1);
    }
    trace(label,{rows});
    assert.ok(rows.length>=3);
    for(const [i,r] of rows.entries()){
      assert.equal(r.page.length,1,q(r));
      const mark=r.page[0],edge=position==='inside'?i%2?'right':'left':position==='outside'?i%2?'left':'right':position;
      assert.equal(mark.value,String(i+1));
      assert.ok(Math.abs(edge==='center'?mark.left-mark.right:mark[edge])<2,q(mark));
      if(side==='footer'){
        assert.deepEqual(r.lines,['Echo Ink QA  ·  '+mark.value]);
        assert.ok(mark.fieldLeft-mark.left>30&&Math.abs(mark.fieldRight-mark.right)<2);
      }
    }
    return rows;
  };
  const choose=async(side,position,key,repeat=false)=>{
    const {choice,data,selected}=await inspect(side,position);
    const index=data.find(v=>v[0]===side&&v[1]===position);
    assert.deepEqual(index[3],position==='inside'?['right','left']:position==='outside'?['left','right']:[position]);
    if(repeat)assert.deepEqual(selected,[side+' '+position]);
    await shot(tag+'-'+key+'-gallery');
    await step(key,()=>click(choice),snapshot,repeat);
    const rows=await verify(side,position,key+' rendered');
    await shot(tag+'-'+key+'-render');
    return rows;
  };
  const addPage=async(offset=3,block=1)=>{
    await leave();
    const p=(await d.word()).blocks[block],node=paper+' p[data-paragraph="'+p.id+'"]';
    await d.clickGlyph(node,offset);await d.select(node,node,offset,offset);await tabTo('insert');
    await step('insert page break',()=>press('分页符'),values);
  };
  return {...t,tag,trace,tabTo,press,leave,toBody,step,cold,resume,frame,inspect,choose,verify,addPage};
}

export async function numberHeader(context){
  const {shot,passed}=context;
  const t=await start(context,book[0],'i031-033'),{d,tag,choose,cold,resume,verify,frame}=t;
  const foot=await frame(),body=values(t.word);
  await choose('header','left','i031');
  assert.deepEqual((await frame()).map(r=>r.lines),foot.map(r=>r.lines));assert.deepEqual(values(await d.word()),body);
  await cold('i031');await verify('header','left','i031 cold');await resume();
  const center=await choose('header','center','i032');
  await t.toBody();await t.tabTo('layout');
  await t.step('landscape',async()=>{await t.press('纸张方向');await t.click(item('横向'))});
  const wide=await verify('header','center','i032 landscape');assert.ok(wide[0].width>center[0].width);
  await cold('i032');await verify('header','center','i032 cold');await resume();
  await choose('header','right','i033');await t.leave();await t.enter(2,'header');
  assert.ok((await d.cursor()).id.includes('/header/'));await shot(tag+'-i033-active');
  const w=await d.word(),src=w.sections[0].headers.find(s=>s.type==='default');
  assert.deepEqual(src.blocks.flatMap(p=>p.runs.filter(r=>r.field).map(r=>r.field)),['PAGE']);
  const files=await cold('i033');assert.match(strFromU8(files[src.partPath]),/w:instr=" *PAGE *"/u);
  await verify('header','right','i033 cold');assert.deepEqual(values(await d.word()),body);
  passed('UI-I031','UI-I032','UI-I033');
}

export async function numberFooter(context){
  const {shot,passed}=context;
  const t=await start(context,book[0],'i036-038'),{d,tag,choose,cold,resume,verify}=t;
  const original=await t.frame();t.trace('original footer',{original});
  const xml=files=>strFromU8(files['word/footer1.xml']);
  const inline=f=>f.match(/<w:fldSimple\b.*?<\/w:fldSimple>/su)?.[0];
  const initial=xml(unzipSync(readFileSync(join(context.project,book[0]))));
  assert.match(inline(initial),/w:instr="PAGE"/u);
  const aligned=async(key,side)=>{
    const files=await cold(key),saved=xml(files);
    assert.equal((saved.match(/<w:p[ >]/gu)??[]).length,1);
    assert.equal(inline(saved),inline(initial));
    assert.ok(saved.includes('Echo Ink QA  ·  '));
    assert.ok(saved.includes('w:jc w:val="'+side+'"'));
    t.trace(key+' XML',{side,part:'word/footer1.xml',paragraphs:1,originalField:inline(initial),savedField:inline(saved)});
  };
  const first=await choose('footer','left','i036'),second=await choose('footer','left','i036-repeat',true);
  assert.deepEqual(first,second);await aligned('i036','left');await verify('footer','left','i036 cold');await resume();
  const old=await choose('footer','center','i037');await t.addPage(7);
  const updated=await verify('footer','center','i037 new page');assert.equal(updated.length,old.length+1);
  await aligned('i037','center');await verify('footer','center','i037 cold');await resume();
  const before=await choose('footer','right','i038');await t.leave();
  await t.click('.word-zoom-controls '+button('放大'));const zoom=await verify('footer','right','i038 zoom');
  assert.ok(zoom[0].width>before[0].width);
  await t.enter(2,'footer',field(2));assert.equal((await d.cursor()).page,2);
  await shot(tag+'-i038-active');await aligned('i038','right');await verify('footer','right','i038 cold');
  passed('UI-I036','UI-I037','UI-I038');
}

export async function storyPageTarget(context){
  const {shot,evaluate,until,passed}=context;
  const t=await start(context,tidal[0],'t192'),baseline=await t.d.status();
  for(const [side,label] of [['header','页眉'],['footer','页脚']]){
    await t.d.clickGlyph(t.d.line('E0000005'),3);const before=await t.d.cursor();
    assert.equal(before.page,6);
    await t.tabTo('layout');await t.press('页眉页脚');await shot(t.tag+'-'+side+'-menu');
    await t.click(item(label));await t.d.observe(area(6,side)+active);
    await t.d.observe(tab('story')+'[aria-selected=true]');
    const point=await t.d.cursor();
    const section=await evaluate('document.querySelector('+q(page(6))+').dataset.wordSection');
    t.log(side,{section,point,before});
    assert.equal(section,'word:section:1');assert.equal(point.page,6);assert.ok(point.id.includes('/'+side+'/even/'));
    await shot(t.tag+'-'+side+'-active');await t.leave();
    await until(()=>evaluate('document.querySelector('+q(tab('layout'))+').ariaSelected==="true"'),'return to layout tab');
    await until(async()=>q(await t.d.cursor())===q(before),'restore body position');
    assert.equal((await t.d.status()).revision,baseline.revision);
    assert.equal((await t.d.status()).dirty,false);
    t.log('return '+side,{tab:'layout',point:await t.d.cursor()});await shot(t.tag+'-'+side+'-back');
  }
  passed('UI-T192');
}

async function pageSettings(context,t,key,start,entry='insert',i=1,cancel=false){
  const {d}=t;
  const {selected}=await t.inspect('footer','left',i,entry);
  await t.click(gallery+' '+button('页码…'));await d.observe(dialog+' [name=story]');
  const options=await context.evaluate('Object.fromEntries(Array.from(document.querySelectorAll("dialog[open] select"),s=>[s.name,{value:s.value,options:Array.from(s.options,o=>o.value)}]))');
  t.log(key+' settings',{options,selected});
  assert.deepEqual(options.side.options,['keep','left','center','right','inside','outside','remove']);
  assert.deepEqual(options.numbering.options,['continue','restart']);
  assert.ok(options.numberFormat.options.includes('upperRoman'));assert.ok(options.variant.options.includes('default'));
  await d.fill('numbering','restart');await d.fill('start',String(start));
  await context.shot(t.tag+'-'+key);
  if(cancel){
    const before=await d.status();await d.press('Escape','Escape',27);
    await context.until(()=>context.evaluate('!document.querySelector("dialog[open]")'),'cancel number settings');
    assert.equal((await d.status()).revision,before.revision);
    return;
  }
  await t.step(key,d.submit);
}
export async function numberOptions(context){
  const t=await start(context,book[0],'i041-042'),{d}=t;
  const initial=await t.frame();
  await pageSettings(context,t,'cancel-4',4,'insert',1,true);
  assert.deepEqual(await t.frame(),initial);assert.equal((await d.status()).dirty,false);
  await pageSettings(context,t,'start-8',8);
  const check=async stage=>{
    const rows=await t.frame();t.log(stage,{rows});
    assert.deepEqual(rows.map(r=>r.page.map(m=>m.value)),Array.from({length:initial.length},(_,i)=>[String(8+i)]));
    assert.ok(rows.every(r=>r.lines[0].includes('Echo Ink QA')));
  };
  await check('start 8');await t.cold('i041');await check('cold start 8');await t.resume();
  const before=await t.frame();await t.inspect('footer','left');
  await context.shot(t.tag+'-delete');await t.step('delete page numbers',()=>t.click(gallery+' '+button('删除页码')));
  const after=await t.frame();t.log('text after removal',{before,after});
  assert.ok(after.every(r=>!r.page.length&&r.lines.join('').includes('Echo Ink QA')));
  const status=await d.status();
  await d.history('撤销');await t.wait(status.cursor-1);
  await context.until(async()=> (await t.frame()).every(p=>p.page.length===1),'all restored PAGE fields painted');
  assert.deepEqual(await t.frame(),before);await context.shot(t.tag+'-restored');
  await d.history('重做');await t.wait(status.cursor);
  await context.until(async()=> (await t.frame()).every(p=>!p.page.length),'all PAGE fields removed on paper after redo');
  assert.deepEqual(await t.frame(),after);
  const bytes=await t.cold('i042');assert.doesNotMatch(strFromU8(bytes['word/footer1.xml']),/\bPAGE\b/u);
  assert.deepEqual((await t.frame()).map(r=>r.lines),after.map(r=>r.lines));
  context.passed('UI-I041','UI-I042');
}

export async function numberMirror(context){
  const t=await start(context,book[0],'i034-040'),{d,choose,cold,resume,verify}=t;
  const {shot,evaluate,until,passed}=context;
  const inside=await choose('header','inside','i034');
  await cold('i034');await verify('header','inside','i034 cold');await resume();
  const outside=await choose('header','outside','i035');
  for(const i of [1,2])assert.ok(Math.abs(inside[i].page[0].left-outside[i].page[0].left)>100);
  await cold('i035');await verify('header','outside','i035 cold');await resume();
  await choose('footer','inside','i039');await t.leave();await t.tabTo('view');await t.press('多页');
  const spread=await verify('footer','inside','spread');
  assert.ok(new Set(spread.map(p=>p.x)).size>=2);await shot(t.tag+'-spread');
  await clickWordRibbon(context,'.page-controls .page-mode-controls button:first-child');
  if(await evaluate('!!document.querySelector(".office-group-popup")'))await d.press('Escape','Escape',27);
  await t.idle();await t.tabTo('view');await t.press('100%');
  await cold('i039');
  const printed='.word-print-preview[open] .word-print-paper .office-page';
  await t.click('.document-reading-controls '+button('打印预览'));await d.observe(printed);
  await until(()=>evaluate('document.querySelectorAll('+q(printed)+').length>=6'),'all print sheets');
  await verify('footer','inside','print preview',printed);await shot(t.tag+'-print');
  await d.press('Escape','Escape',27);await until(()=>evaluate('!document.querySelector(".word-print-preview[open]")'),'close print preview');
  await resume();
  const old=await choose('footer','outside','i040');
  const locate=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page")).findIndex(p=>p.textContent.includes("设备交接"))');
  const before=await locate();assert.equal(before,1);await t.addPage();
  const after=await locate(),newRows=await verify('footer','outside','shifted');
  t.log('body moved',{text:'设备交接',before:before+1,after:after+1});
  assert.equal(after,before+1);assert.ok(Math.abs(old[before].page[0].left-newRows[after].page[0].left)>100);
  await cold('i040');await verify('footer','outside','i040 cold');assert.equal(await locate(),after);
  passed('UI-I034','UI-I035','UI-I039','UI-I040');
}

export async function storyPageTab(context){
  const t=await start(context,mixed[0],'t191'),{d}=t;
  await t.addPage();const original=await t.frame();t.log('added page in first section',{original});
  assert.equal(original[1].section,'word:section:0');
  const insert=await t.inspect('footer','outside');
  await d.press('Escape','Escape',27);await t.idle();
  const layout=await t.inspect('footer','outside',1,'layout');
  assert.deepEqual(layout.data,insert.data);await context.shot(t.tag+'-layout');
  await t.step('mirrored footer',()=>t.click(layout.choice));
  await t.leave();await t.enter(1,'footer');
  const linked=await t.inspect('footer','outside',1,'story');
  assert.deepEqual(linked.selected,['footer outside']);
  await context.shot(t.tag+'-footer');await d.press('Escape','Escape',27);await t.idle();await t.leave();
  await pageSettings(context,t,'restart',7,'layout');
  const check=async label=>{
    const rows=await t.frame();t.log(label,{rows});
    assert.equal(rows[0].page[0].value,'7');assert.equal(rows[1].page[0].value,'8');
    assert.ok(rows[0].page[0].right<2&&rows[1].page[0].left<2);
    const layout=(await d.word()).sections.map(s=>s.pageLayout?.pageNumberStart??null);
    assert.deepEqual(layout,[7,null,null]);
    assert.ok(rows.at(-1).page.length);
    assert.equal(rows.at(-1).page[0].value,String(6+rows.length));
  };
  await check('section continuity');await t.cold('t191');await check('cold continuity');
  context.passed('UI-T191');
}

async function each(context,key,fn){
  for(const [i,name] of both.entries()){
    if(i)await context.toggleMax(false);
    const t=await start(context,name,key);
    await fn(t,name);
  }
}
async function splitSection(t,index=1){
  await t.leave();
  const p=(await t.d.word()).blocks[index],e=paper+' p[data-paragraph="'+p.id+'"]';
  await t.d.clickGlyph(e,2);await t.d.select(e,e,2,2);await t.tabTo('layout');await t.press('分节符');
  await t.step('new section on next page',()=>t.click(item('下一页')));
  const rows=await t.frame();t.log('after split',{rows});
  assert.equal(rows[0].section,'word:section:0');assert.equal(rows[1].section,'word:section:1');
}
async function activate(t,i,side){
  await t.leave();await t.enter(i,side);
  await t.d.observe(tab('story')+'[aria-selected=true]');
}
export async function storyItems(context){
  const {evaluate,shot,passed,until}=context;
  await each(context,'s020',async t=>{
    const {d,tag}=t;
    await splitSection(t);
    const after=await d.status();
    await activate(t,1,'header');
    const inspect=async (page,section,last=false)=>{
      const at=area(page,'header')+active;
      await d.observe(at);
      const focus=await until(async()=>{
        const point=await d.cursor();
        return point?.page===page && point.visible && point;
      },'header caret on page '+page);
      const props=await evaluate('('+function(sel){
        const element=document.querySelector(sel);
        const disabled=label=>document.querySelector('.document-ribbon:not([hidden]) button[aria-label="'+label+'"]').disabled;
        return {label:element.querySelector('.word-story-editor-label').textContent,
          section:element.closest('[data-word-section]').dataset.wordSection,type:element.dataset.wordStoryType,
          first:disabled('前一项'),last:disabled('后一项')};
      }+')('+q(at)+')');
      t.log('navigation',{focus,props});
      if(section!==undefined){
        assert.equal(props.section,'word:section:'+section);
        assert.match(props.label,new RegExp('第 '+(section+1)+' 节'));
        assert.equal(props.type,'default');
      }
      assert.equal(props.first,page===1);assert.equal(props.last,last);
      assert.equal((await d.status()).cursor,after.cursor);
    };
    const available=await evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>p.hasAttribute("data-blank-section-page")?0:Number(p.dataset.documentPage)).filter(Boolean)');
    const count=available.at(-1);
    assert.deepEqual(available.slice(0,2),[1,2]);
    if(tag.endsWith('D009'))assert.deepEqual(available,[1,2,3,5]);
    await inspect(1,0);await shot(tag+'-first');
    await t.press('后一项');await inspect(2,1,count===2);await shot(tag+'-second');
    await t.press('前一项');await inspect(1,0);
    for(const i of available.slice(1)){
      await t.press('后一项');await inspect(i,undefined,i===count);
    }
    await shot(tag+'-last');
    for(const i of available.slice(0,-1).reverse()){
      await t.press('前一项');await inspect(i,i===1?0:undefined);
    }
    await t.leave();await t.cold('split');
    const pages=await t.frame();
    assert.deepEqual(pages.slice(0,2).map(p=>p.section),['word:section:0','word:section:1']);
  });
  passed('UI-S020');
}

export async function storyAutoText(context){
  const {shot,passed}=context;
  await each(context,'s044-047',async(t,name)=>{
    const {d,tag,frame}=t;
    if(name===mixed[0])await t.addPage();
    const auto=async(side,label,id)=>{
      await activate(t,1,side);await t.press('自动图文集');await d.observe(item(label));await shot(tag+'-'+id+'-menu');
      await t.step(id,()=>t.click(item(label)));await t.leave();
      const rows=await frame(side);t.log(id+' visible',{rows});await shot(tag+'-'+id);
      return rows;
    };
    const header=await auto('header','第 X 页','s045');
    assert.ok(header[0].lines.join('').endsWith('第 1 页'));assert.ok(header[1].lines.join('').endsWith('第 2 页'));
    const dash=await auto('footer','－ 页码 －','s044');
    assert.ok(dash[0].lines.join('').endsWith('－ 1 －'));assert.ok(dash[1].lines.join('').endsWith('－ 2 －'));
    const total=await auto('footer','共 Y 页','s046');
    const counts=rows=>{
      for(const p of [rows[0],rows[1],rows.at(-1)])assert.ok(p.lines.join('').endsWith('共 '+rows.length+' 页'),q(p));
    };
    counts(total);await t.addPage(1);
    if((await frame()).length===total.length)await t.addPage(2,2);
    const next=await frame();t.log('page count after break',{next});counts(next);assert.ok(next.length>total.length);
    const final=await auto('footer','第 X 页 共 Y 页','s047');
    for(const p of [final[0],final[1],final.at(-1)])assert.ok(p.lines.join('').endsWith('第 '+p.index+' 页 共 '+final.length+' 页'),q(p));
    await splitSection(t,0);await pageSettings(context,t,'restart-9',9,'insert',2);
    const verify=async label=>{
      const rows=await frame();t.log(label,{rows});
      assert.ok(rows[0].lines.join('').endsWith('第 1 页 共 '+rows.length+' 页'));
      assert.ok(rows[1].lines.join('').endsWith('第 9 页 共 '+rows.length+' 页'));
      assert.ok(rows.at(-1).lines.join('').endsWith('共 '+rows.length+' 页'));
    };
    await verify('independent restart and total');await shot(tag+'-section');
    const bytes=await t.cold('auto');
    const footer=strFromU8(bytes['word/footer1.xml']);
    assert.equal((footer.match(/w:instr=" *NUMPAGES *"/gu)??[]).length,2);
    await verify('cold');
  });
  passed('UI-S044','UI-S045','UI-S046','UI-S047');
}

async function writeStory(t,i,side,text){
  await activate(t,i,side);
  const p=area(i,side)+' p',length=(await t.d.text(p)).length;
  if(length)await t.d.clickGlyph(p,0);
  await t.step('input '+text,()=>t.d.typing(text));
  await t.leave();
}
async function checkLinks(t,context,i,side,h,f){
  await activate(t,i,side);
  const controls=await context.evaluate('('+function(){
    const current=document.querySelector('[data-word-story-active]');
    return {label:current.querySelector('.word-story-editor-label')?.textContent,
      toggles:['页眉同前节','页脚同前节'].map(label=>{
        const b=document.querySelector('.document-ribbon:not([hidden]) button[aria-label="'+label+'"]');
        return [b.disabled,b.ariaPressed==='true'];
      })};
  }+')()');
  t.log('links '+i+' '+side,{controls});
  assert.deepEqual(controls.toggles,[[i===1,h],[i===1,f]]);
  assert.equal(controls.label.includes('与上一节相同'),side==='header'?h:f);
}
export async function storyLinkOptions(context){
  await each(context,'s021-026',async t=>{
    const {d,tag}=t;
    await writeStory(t,1,'header','母版');
    await checkLinks(t,context,1,'header',false,false);await context.shot(tag+'-first');
    await splitSection(t);
    const owner=(w,i,side)=>w.sections[i][side+'s'].find(f=>f.type==='default');
    const w=await d.word();
    for(const side of ['header','footer']){
      assert.equal(owner(w,0,side).partPath,owner(w,1,side).partPath);assert.equal(owner(w,1,side).inherited,true);
    }
    await checkLinks(t,context,2,'header',true,true);await context.shot(tag+'-inherited');
    await t.step('unlink header',()=>t.press('页眉同前节'));await checkLinks(t,context,2,'header',false,true);
    await writeStory(t,2,'header','次节');
    const changed=await d.word();
    assert.equal(sectionText(changed.sections[0],'header'),sectionText(w.sections[0],'header'));
    assert.ok(sectionText(changed.sections[1],'header').startsWith('次节'));
    await checkLinks(t,context,2,'footer',false,true);await context.shot(tag+'-header-only');
    await t.press('页眉同前节');await d.observe(item('用上一节替换本节页眉'));await context.shot(tag+'-confirm');
    const pos=await d.status();await t.click(item('取消'));
    assert.equal((await d.status()).revision,pos.revision);assert.deepEqual(snapshot(await d.word()),snapshot(changed));
    await t.press('页眉同前节');await t.step('relink header',()=>t.click(item('用上一节替换本节页眉')));
    await checkLinks(t,context,2,'header',true,true);
    await t.step('unlink footer',()=>t.press('页脚同前节'));
    await checkLinks(t,context,2,'footer',true,false);await context.shot(tag+'-footer-only');
    await writeStory(t,1,'header','联动');await writeStory(t,1,'footer','独立');
    const final=await d.word();
    for(const i of [0,1]){
      assert.ok(sectionText(final.sections[i],'header').startsWith('联动'));
      assert.equal(sectionText(final.sections[i],'footer').includes('独立'),!i);
    }
    await t.cold('links');
    await t.resume();await activate(t,2,'header');
    const settings=async()=>{
      await t.press('页眉页脚选项');await d.observe(dialog+' [name=first]');
      const state=await context.evaluate('(["first","even"]).map((key,i)=>[document.querySelector("dialog[open] [name="+key+"]").checked,document.querySelector(".document-ribbon:not([hidden]) button[aria-label="+["首页不同","奇偶页不同"][i]+"]").ariaPressed==="true"])');
      t.log('option comparison',{state});return state;
    };
    assert.deepEqual(await settings(),[[false,false],[false,false]]);
    await d.fill('first',true);await d.fill('even',true);await context.shot(tag+'-settings');
    const old=await d.status();await d.press('Escape','Escape',27);await t.idle();
    assert.equal((await d.status()).revision,old.revision);
    assert.deepEqual(await settings(),[[false,false],[false,false]]);await d.fill('first',true);await d.fill('even',true);
    await t.step('current first page and global odd even',d.submit);
    const options=await d.word();assert.equal(options.sections[1].differentFirstPage,true);
    assert.ok(!options.sections[0].differentFirstPage&&options.evenAndOddHeaders);
    await activate(t,2,'header');assert.deepEqual(await settings(),[[true,true],[true,true]]);
    await d.press('Escape','Escape',27);await t.idle();await t.cold('options');
  });
  context.passed('UI-S021','UI-S022','UI-S026');
}

export async function storyDeleteOptions(context){
  await each(context,'s033-038',async t=>{
    const {d,tag}=t;
    await writeStory(t,1,'header','档案');await splitSection(t);
    await activate(t,2,'footer');await pageSettings(context,t,'restart',8,'story',2);
    const verify=async label=>{
      const rows=await t.frame();t.log(label,{rows});
      assert.equal(rows[0].page[0].value,'1');assert.equal(rows[1].page[0].value,'8');
      assert.ok(rows[1].lines.join('').includes('Echo Ink QA'));
      for(const p of rows.filter(p=>p.section==='word:section:1'))assert.equal(p.page[0].value,String(p.index+6));
    };
    await verify('start 8');
    await checkLinks(t,context,2,'footer',true,true);
    await t.step('unlink footer',()=>t.press('页脚同前节'));await verify('start 8 unlinked');
    await checkLinks(t,context,2,'footer',true,false);await t.press('页脚同前节');
    await t.step('relink footer',()=>t.click(item('用上一节替换本节页脚')));await verify('start 8 linked');
    await t.cold('numbering');await verify('start 8 cold');await t.resume();
    const clear=async(side,scope)=>{
      const title=side==='footer'?'页脚':'页眉',key=tag+'-'+side;
      const before=snapshot(await d.word()),pos=await d.status();
      const options=async()=>{
        await activate(t,2,side);await t.press(title+'菜单');await t.click(item('删除'+title));await d.observe(dialog+' [name=scope]');
        const values=await context.evaluate('Array.from(document.querySelector("dialog[open] select[name=scope]").options,o=>o.value)');
        t.log('clear '+side+' options',{values});assert.deepEqual(values,['variant','section','document']);
        await d.fill('scope',scope);
      };
      await options();await context.shot(key+'-scope');await d.press('Escape','Escape',27);await t.idle();
      assert.equal((await d.status()).revision,pos.revision);assert.deepEqual(snapshot(await d.word()),before);
      await options();await t.step('clear '+side,d.submit);await t.leave();await context.shot(key+'-result');
    };
    const baseline=await d.word();
    const content=(w,side)=>w.sections.map(s=>sectionText(s,side));
    const header=content(baseline,'header'),footer=content(baseline,'footer');
    const expected=(entries,next)=>entries.map((v,i)=>i===1?next:v);
    await activate(t,2,'footer');await t.inspect('footer','left',2,'story');
    await t.step('remove PAGE field only',()=>t.click(gallery+' '+button('删除页码')));
    await t.leave();
    const changed=await t.frame();t.log('page removed',{changed});await context.shot(tag+'-page');
    assert.ok(changed[1].lines.join('').includes('Echo Ink QA'));assert.equal(changed[1].page.length,0);
    assert.equal(changed[0].page[0].value,'1');
    const cursor=(await d.status()).cursor;await d.history('撤销');await t.wait(cursor-1);
    assert.deepEqual(snapshot(await d.word()),snapshot(baseline));await d.observe(field(2));
    await verify('restore after remove PAGE only');
    await clear('footer','section');
    const blank=await t.frame();t.log('footer removed',{blank});
    assert.equal(blank[1].lines.join('').trim(),'');assert.equal(blank[1].page.length,0);
    assert.deepEqual(content(await d.word(),'footer'),expected(footer,''));
    assert.deepEqual(content(await d.word(),'header'),header);
    await clear('header','variant');
    assert.deepEqual(content(await d.word(),'header'),expected(header,''));
    assert.deepEqual(content(await d.word(),'footer'),expected(footer,''));
    await t.cold('clear');
  });
  context.passed('UI-S033','UI-S035','UI-S037','UI-S038');
}

const localImage='docx-72-berth-route.png';
export const photoFixtures=[...both,localImage];
export async function storyPhoto(context){
  await each(context,'s048',async(t,name)=>{
    const {d,tag}=t;
    if(name===mixed[0])await t.addPage();
    const images=async stage=>{
      const info=await context.evaluate('('+function(selector){
        return [...document.querySelectorAll(selector)].map(page=>{
          const pics=[...page.querySelectorAll('header.word-page-story img')];
          const outside=[...page.querySelectorAll('img')].filter(i=>!i.closest('header.word-page-story')).length;
          return {outside,header:pics.map(p=>[p.complete,p.naturalWidth,p.naturalHeight,p.getBoundingClientRect().width])};
        });
      }+')('+q(paper)+')');
      t.log(stage,{info});return info;
    };
    const base=await images('initial');
    const choose=async()=>{
      await activate(t,1,'header');await t.press('图片');await d.observe(item('本地图片…'));
      await t.click(item('本地图片…'));await d.observe(d.picker);
    };
    const before=await d.status();
    await choose();await d.press('Escape','Escape',27);
    await context.until(()=>context.evaluate('!document.querySelector(".path-picker[open]")'),'cancel local picture');
    assert.equal((await d.status()).revision,before.revision);await t.leave();
    assert.deepEqual(await images('cancelled'),base);
    const project=w=>w.sections.map(s=>s.headers?.map(h=>[h.partPath,h.blocks.map(p=>[p.type,p.text,p.runs?.length,p.runs?.map(r=>Object.keys(r).sort())])]));
    await choose();await t.step('insert local image',()=>d.pick(localImage),project);
    await t.leave();
    const check=async label=>{
      const after=await images(label);
      assert.deepEqual(after.map(i=>i.outside),base.map(i=>i.outside));
      for(const i of [0,1]){
        assert.equal(after[i].header.length,base[i].header.length+1);
        const [complete,width,height,rendered]=after[i].header.at(-1);
        assert.ok(complete&&width>0&&height>0&&rendered>0);
      }
    };
    await check('after returning to body');await context.shot(tag+'-repeat');
    const owner=(await d.word()).sections[0].headers.find(h=>h.type==='default').partPath;
    const bytes=await t.cold('image',project);
    const rels=owner.replace('word/','word/_rels/')+'.rels',doc=strFromU8(bytes[owner]);
    assert.equal((doc.match(/<w:drawing\b/gu)??[]).length,1);
    assert.match(strFromU8(bytes[rels]),/\/image"/u);
    const digest=sha(readFileSync(join(context.project,localImage)));
    const media=Object.keys(bytes).filter(k=>k.startsWith('word/media/')&&sha(bytes[k])===digest);
    t.log('owned image',{owner,rels,media,digest});assert.equal(media.length,1);await check('cold');
  });
  context.passed('UI-S048');
}

const currentHeader=w=>w.sections[0].headers.find(s=>s.type==='default')?.blocks[0];
const bottomEdge=w=>currentHeader(w)?.paragraphFormat?.borders?.bottom??null;
async function rightMargin(context,t){
  await t.toBody();await t.tabTo('layout');
  const control=ribbon+' input[aria-label="右（厘米）"]';
  await t.d.observe(control+':enabled');
  await t.step('right margin 3.4cm',()=>context.valueOf(control,'3.4'),w=>w.sections[0].pageLayout.margins.right);
}
async function preview(context,t,inspect){
  const root='.word-print-preview[open] .word-print-paper .office-page';
  await t.click('.document-reading-controls '+button('打印预览'));await t.d.observe(root);
  await inspect(root);
  await t.d.press('Escape','Escape',27);await context.until(()=>context.evaluate('!document.querySelector(".word-print-preview[open]")'),'close print preview');
  await t.resume();
}
export async function storyRuleOptions(context){
  await each(context,'s039-043',async t=>{
    const {d,tag}=t;
    const read=async(label,selector=paper)=>{
      const o=await context.evaluate('('+function(selector){
        const page=document.querySelector(selector),head=page.querySelector('header.word-page-story');
        const body=[...page.querySelectorAll('p[data-word-borders]')].find(p=>!p.closest('.word-page-story'));
        const border=body?.querySelector('[data-word-border-edge=bottom]');
        const edge=head?.querySelector('[data-word-border-edge=bottom]');
        const rule=edge&&getComputedStyle(edge),r=edge?.getBoundingClientRect(),h=head?.getBoundingClientRect();
        return {title:body?.textContent,body:border&&getComputedStyle(border).borderBottomColor,
          text:head?.textContent,ink:head?.querySelector('p')&&getComputedStyle(head.querySelector('p')).color,
          width:h?.width,edge:edge&&{style:rule.borderBottomStyle,color:rule.borderBottomColor,
            weight:rule.borderBottomWidth,gradient:rule.backgroundImage,mask:rule.maskImage,kind:edge.dataset.wordStoryRule,
            left:r.left-h.left,right:h.right-r.right,height:r.height,width:r.width}};
      }+')('+q(selector)+')');
      t.log(label,{o});return o;
    };
    const initial=await read('initial');
    assert.ok(initial.body&&initial.body.startsWith('rgb('));
    const rgb=initial.body.match(/\d+/gu).map(Number);assert.ok(rgb[2]>rgb[0]);
    await writeStory(t,1,'header','北湾');
    const apply=async(style,color='#000000')=>{
      await activate(t,1,'header');await t.press('页眉横线');
      const select='.form-popover select';await d.observe(select);await context.valueOf(select,style);
      await context.valueOf('.form-popover input[type=color]',color);
      await t.step(style+' '+color,()=>t.click('.form-popover button[type=submit]'),bottomEdge);
      await t.leave();
      const after=bottomEdge(await d.word());
      const expected=style==='none'?null:style;
      assert.equal(after?.style??null,expected);
      const state=await read(style+' '+color);
      assert.equal(state.body,initial.body);
      if(style==='none')assert.ok(!state.edge);
      else {
        assert.ok(state.edge?.width>100,q(state));
        assert.ok(Math.abs(state.edge.left)<1.5&&Math.abs(state.edge.right)<1.5,q(state.edge));
        const plain={single:'solid',double:'double',dotted:'dotted',dashed:'dashed'};
        if(plain[style])assert.equal(state.edge.style,plain[style]);
        else{
          assert.equal(state.edge.kind,style.toLowerCase());
          assert.notEqual(style.endsWith('ave')?state.edge.mask:state.edge.gradient,'none');
        }
      }
      await context.shot(tag+'-'+style+'-'+color.slice(1));return state;
    };
    const black=await apply('single'),red=await apply('single','#cc3311');
    assert.equal(red.edge.color,'rgb(204, 51, 17)');assert.notEqual(red.edge.color,black.edge.color);assert.equal(red.ink,black.ink);
    assert.equal(red.text,black.text);
    await apply('none');await t.cold('line-clear',bottomEdge);
    assert.ok(!(await read('cold no line')).edge);await t.resume();
    await t.click('.word-zoom-controls '+button('放大'));
    for(const style of ['single','dotted','dashed','dotDash','double','triple']){
      const row=await apply(style,'#3266aa');assert.ok(row.width>black.width);
    }
    for(const [style,percent] of [['thickThinMediumGap','50% 75%'],['thinThickMediumGap','25% 50%']]){
      const row=await apply(style);assert.ok(percent.split(' ').every(value=>row.edge.gradient.includes(value)),q(row.edge));
      await t.cold(style,bottomEdge);await preview(context,t,async selector=>{
        const printed=await read('print '+style,selector);
        assert.equal(printed.edge.gradient,row.edge.gradient);await context.shot(tag+'-print-'+style);
      });
    }
    for(const style of ['wave','doubleWave','dashDotStroked'])await apply(style);
    const wide=await apply('threeDEmboss');
    await rightMargin(context,t);
    const narrow=await read('right margin');assert.ok(narrow.edge.width<wide.edge.width-10);
    assert.ok(Math.abs(narrow.edge.right)<1.5&&Math.abs(narrow.edge.left)<1.5);
    await t.cold('rules',bottomEdge);assert.equal((await read('cold')).edge.kind,'threedemboss');
  });
  context.passed('UI-S039','UI-S040','UI-S041','UI-S042','UI-S043');
}

export async function storyFields(context){
  await each(context,'s023-030',async t=>{
    const {d,tag}=t;
    const group=area(1,'header')+' p',date='2026-08-01';
    await writeStory(t,1,'header','北湾站');
    await activate(t,1,'header');await t.press('对齐制表位');await d.observe('.form-popover select');
    await context.valueOf('.form-popover select','right');await t.step('right alignment tab',()=>t.click('.form-popover button[type=submit]'));
    await activate(t,1,'header');
    const end=(await d.text(group)).length;
    await d.select(group,group,end,end);await t.step('type literal date',()=>d.typing(date));
    await t.leave();
    const measure=async label=>{
      const m=await context.evaluate('('+function(selector){
        const head=document.querySelector(selector),p=head.querySelector('p'),bounds=head.getBoundingClientRect();
        const tab=p.querySelector('[data-word-positional-tab=right]'),range=new Range();
        range.selectNodeContents(p);const nodes=Array.from(range.getClientRects()).filter(r=>r.width>0);
        return {text:p.textContent,width:bounds.width,left:nodes[0].left-bounds.left,
          right:bounds.right-nodes.at(-1).right,tab:tab?.getBoundingClientRect().width,
          date:p.querySelector('[title*="DATE"]')?.title};
      }+')('+q(page(1)+' > header.word-page-story')+')');
      t.log(label,{m});assert.ok(m.text.startsWith('北湾站')&&m.text.endsWith(date),q(m));
      assert.ok(Math.abs(m.left)<1.5&&Math.abs(m.right)<1.5&&m.tab>30,q(m));return m;
    };
    const narrow=await measure('initial alignment');
    await t.toBody();await t.tabTo('layout');
    await t.step('increase paper width',async()=>{await t.press('纸张方向');await t.click(item('横向'))});
    const wide=await measure('landscape');assert.ok(wide.width>narrow.width&&wide.tab>narrow.tab);
    await context.shot(tag+'-align');
    await activate(t,1,'header');await d.clickGlyph(group,3);await d.select(group,group,3,3);
    assert.equal((await d.cursor()).offset,3);
    await t.press('日期和时间');await d.observe(dialog+' [name=mask]');
    await d.fill('mask','yyyy年M月d日');await d.fill('update',true);
    await context.shot(tag+'-date');await t.step('dynamic local date at offset 3',d.submit);
    await activate(t,1,'header');const local=await measure('resume date');
    assert.match(local.text,/^北湾站\d{4}年\d{1,2}月\d{1,2}日/u);
    assert.match(local.date,/自动更新日期.*yyyy年M月d日/u);
    await t.leave();await activate(t,1,'footer');await t.step('NUMPAGES after PAGE',()=>t.press('插入总页数'));
    await t.leave();
    const pages=async label=>{
      const rows=await t.frame();t.log(label,{rows});
      for(const r of rows.slice(0,2).filter(r=>r.section==='word:section:0')){
        assert.equal(r.lines.join('').endsWith(String(r.index)+rows.length),true,q(r));
        assert.equal(r.total[0].value,String(rows.length));assert.equal(r.page[0].value,String(r.index));
      }
      return rows;
    };
    const old=await pages('initial total');await t.addPage();
    const next=await pages('new total');assert.ok(next.length>old.length);
    assert.ok(next[1].section==='word:section:0');
    await context.shot(tag+'-field');await t.cold('fields');
    const after=await measure('cold');assert.match(after.date,/自动更新日期.*yyyy年M月d日/u);
    await pages('cold total');
  });
  context.passed('UI-S023','UI-S029','UI-S030');
}

export async function facingNumbers(context){
  const t=await start(context,facing[0],'t203'),{d}=t;
  const roman=['I','II','XIX','XXXI'],decimal=['1','2','19','31'];
  const options=[['upperRoman','inside'],['decimal','outside'],['upperRoman','center']];
  const projection=w=>[snapshot(w),w.sections.map(s=>s.pageLayout?.pageNumberFormat??'decimal')];
  const first=await t.frame();assert.equal(first.length,4);
  assert.ok(first.every(row=>!row.page.length));
  for(const [format,pos] of options){
    const key=format+'-'+pos;
    await t.inspect('footer',pos,1,'layout');
    await t.click(gallery+' '+button('页码…'));await d.observe(dialog+' [name=story]');
    for(const [k,v] of Object.entries({scope:'document',story:'footer',side:pos,numberFormat:format}))await d.fill(k,v);
    await context.shot(t.tag+'-'+key+'-settings');
    const after=await t.step(key,d.submit,projection);
    assert.deepEqual(after[1],[format,format,format]);
    assert.deepEqual(after[0].map(row=>row.start),[null,19,31]);
    const verify=async(label,visible)=>{
      const rows=(await t.frame()).filter(r=>r.width>0);
      t.log(label+' '+key,{rows});
      assert.deepEqual(rows.map(r=>r.index),visible??first.map(r=>r.index));
      for(const {page,index} of rows){
        assert.equal(page.length,1);const mark=page[0];
        assert.equal(mark.value,(format==='upperRoman'?roman:decimal)[index-1]);
        const edge=(pos==='inside')===Boolean(index%2)?'left':'right';
        assert.ok(Math.abs(pos==='center'?mark.fieldLeft-mark.fieldRight:mark['field'+(edge==='left'?'Left':'Right')])<2,q(mark));
      }
      if(visible){
        const [even,odd]=rows;
        assert.ok(even.x<odd.x);assert.ok(even.width<odd.width);
        const left=even.page[0],right=odd.page[0];
        if(pos==='inside')assert.ok(Math.abs(left.fieldRight-right.fieldLeft)<2);
        if(pos==='outside')assert.ok(Math.abs(left.fieldLeft-right.fieldRight)<2);
      }
    };
    await t.leave();await verify('paper');await t.tabTo('view');await t.press('多页');
    const cover='.page-mode-controls '+button('独立封面');
    if(!await context.evaluate('document.querySelector('+q(cover)+').ariaPressed==="true"')){
      await clickWordRibbon(context,cover);await t.idle();
    }
    await context.valueOf('.page-controls input[type=number]','2');await t.idle();
    await verify('spread',[2,3]);await context.shot(t.tag+'-'+key+'-spread');
    await clickWordRibbon(context,'.page-controls .page-mode-controls button:first-child');await t.idle();
    if(await context.evaluate('!!document.querySelector(".office-group-popup")'))await d.press('Escape','Escape',27);
    await t.tabTo('view');await t.press('100%');
    const bytes=await t.cold(key,projection);
    const xml=strFromU8(bytes['word/document.xml']);
    if(format==='upperRoman')assert.match(xml,/w:fmt="upperRoman"/u);
    else assert.doesNotMatch(xml,/w:fmt="upperRoman"/u);
    await verify('reopened');
    if(pos!=='center')await t.resume();
  }
  context.passed('UI-T203');
}

export async function storyRuleTidal(context){
  const pageLine='<w:pgBorders w:offsetFrom="page"><w:top w:val="dashed" w:sz="12" w:space="8" w:color="A25518"/></w:pgBorders>';
  const bodyLine='<w:pBdr><w:bottom w:val="single" w:sz="8" w:color="336699"/></w:pBdr>';
  const t=await start(context,tidal[0],'t200',xml=>xml
    .replace('<w:pPr/>','<w:pPr>'+bodyLine+'</w:pPr>')
    .replace('<w:titlePg/>',pageLine+'<w:titlePg/>')),{d}=t;
  const project=w=>{
    const section=w.sections[0];
    const header=section.headers.find(h=>h.type==='first').blocks[0];
    return {edge:header.paragraphFormat?.borders?.bottom??null,header:header.text,
      runs:header.runs.map(r=>[r.text,r.field,r.positionalTab]),body:w.blocks[0].paragraphFormat.borders.bottom,
      page:section.pageLayout.pageBorders.edges.top,other:section.headers.filter(h=>h.type!=='first').map(h=>h.blocks.map(p=>p.text))};
  };
  const original=project(t.word);assert.equal(original.edge,null);
  assert.equal(original.page.style,'dashed');assert.equal(original.body.style,'single');
  const keep=async style=>{
    const {edge,body,page,other}=project(await d.word());
    assert.equal(edge?.style??null,style);
    assert.deepEqual({body,page,other},{body:original.body,page:original.page,other:original.other});
  };
  const apply=async style=>{
    await activate(t,1,'header');await t.press('页眉横线');await d.observe('.form-popover select');
    await context.valueOf('.form-popover select',style);
    await context.valueOf('.form-popover input[type=color]','#932636');
    await t.step('header '+style,()=>t.click('.form-popover button[type=submit]'),project);
    await t.leave();await keep(style==='none'?null:style);
    const row=await context.evaluate(`(()=>{
      const paper=document.querySelector(${q(page(1))});
      const body=paper.querySelector('p[data-word-paper-text] [data-word-border-edge=bottom]');
      const header=paper.querySelector('header [data-word-border-edge=bottom]');
      const border=paper.querySelector('[data-word-page-border]');
      return {body:body&&getComputedStyle(body).borderBottomColor,header:header&&getComputedStyle(header).borderBottomStyle,
        page:border&&getComputedStyle(border).borderTopColor}
    })()`);
    t.log(style,{row});assert.equal(row.body,'rgb(51, 102, 153)');assert.equal(row.page,'rgb(162, 85, 24)');
    assert.equal(row.header,style==='none'?null:style.toLowerCase());await context.shot('tidal-'+style);
  };
  await apply('double');await apply('dashed');await apply('none');
  await t.cold('removed',project);await t.resume();
  const head=area(1,'header')+' p';
  await activate(t,1,'header');await d.select(head,head,0,0);
  await t.step('left text',()=>d.typing('北湾 '),project);
  await activate(t,1,'header');await t.press('对齐制表位');await d.observe('.form-popover select');
  await context.valueOf('.form-popover select','right');await t.step('alignment tab',()=>t.click('.form-popover button[type=submit]'),project);
  await activate(t,1,'header');const n=(await d.text(head)).length;
  await d.select(head,head,n,n);await t.step('right text',()=>d.typing('右侧'),project);
  await t.leave();
  const measure=async label=>{
    await keep(null);
    const row=await context.evaluate(`(()=>{
      const line=document.querySelector(${q(page(1)+' > header.word-page-story p')}),box=line.getBoundingClientRect();
      const tab=line.querySelector('[data-word-positional-tab=right]');
      const range=new Range();range.selectNodeContents(line);
      const rs=Array.from(range.getClientRects()).filter(r=>r.width>0);
      return {text:line.textContent,left:rs[0].left-box.left,right:box.right-rs.at(-1).right,
        tab:tab?.getBoundingClientRect().width,field:line.querySelector('[data-word-page-field=PAGE]')?.textContent}
    })()`);
    t.log(label,{row});assert.ok(row.text.startsWith('北湾 ')&&row.text.endsWith('右侧'));
    assert.equal(row.field,'1');assert.ok(Math.abs(row.left)<2&&Math.abs(row.right)<2&&row.tab>30);await context.shot('tidal-'+label);
  };
  await measure('alignment');await t.cold('text',project);await measure('reopened');
  context.passed('UI-T200');
}
