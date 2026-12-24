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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
export const fixtures=[
  'docx-01-operations-handbook.docx','docx-02-mixed-sections.docx','docx-09-section-paper-settings.docx',
  'docx-10-section-columns-and-breaks.docx','docx-15-paragraph-pagination.docx','docx-17-paragraph-surfaces-and-tabs.docx',
  'docx-51-heading-contents.docx','docx-53-cedar-well-east-asian-typography.docx','docx-68-south-reach-grid-and-floating-table.docx',
  'docx-69-tidal-intake-headers.docx','docx-73-south-reach-theme-schemes.docx','docx-77-south-reach-header-watermarks.docx',
  'docx-99-strict-annex-f-art-borders.docx','docx-99-transitional-annex-f-art-borders.docx'
];
const [book,mixed,paper,cols,numbered,para,toc,typography,grid,linked,theme,marks,strict,ordinary]=fixtures;
const hash=v=>createHash('sha256').update(JSON.stringify(v)).digest('hex');
const q=JSON.stringify;
const clean=v=>JSON.parse(q(v));
const ribbon='.document-ribbon:not([hidden]) ';
const button=t=>'button[aria-label='+q(t)+']';
const menu=t=>'.menu[role=menu] '+button(t);
const page='.document-body .office-page[data-document-page]';
const block=p=>page+' p[data-paragraph='+q(p.id)+']';
const setting='dialog.word-settings[open]';
const ctrl=name=>setting+' [name='+q(name)+']';
const pt=v=>v*72/2.54;
const close=(a,b,eps=.05)=>assert.ok(Math.abs(a-b)<eps,a+' not within '+eps+' of '+b);
const stories=w=>w.sections.map(s=>[...(s.headers??[]),...(s.footers??[])].map(f=>[f.type,!!f.inherited,f.partPath]));
const content=w=>w.blocks.map(p=>p.type==='paragraph'?p.text:p.type);
const project=w=>clean({
  blocks:w.blocks.map(p=>p.type==='paragraph'?[p.text,p.styleId,p.outlineLevel,p.paragraphFormat,
    hash(p.runs.map(r=>[r.text,r.bold,r.italic,r.fontSize,r.color,r.break?.kind]))]:p.type),
  sections:w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout,!!s.differentFirstPage]),
  odd:!!w.evenAndOddHeaders,stories:stories(w),background:[w.pageBackground,w.pageBackgroundTheme,w.pageBackgroundImage],
  flags:w.settings?.flags,theme:w.theme?.name,watermarks:w.watermarks,
});
const scene=async(context,key,name,projection=project)=>{
  const d=await layoutRibbonScenario(context,key,name,projection);
  const check=(fn,...args)=>context.evaluate('('+fn+')('+args.map(q).join(',')+')');
  const shot=tag=>context.shot(key+'-'+tag);
  const get=s=>check(sel=>document.querySelector(sel)?.value,s);
  const draft=async(tag,keys)=>{
    const report=await check((form,names)=>{
      const node=document.querySelector(form),preview=node.querySelector('.word-page-sample,.word-border-sample');
      const b=preview?.getBoundingClientRect();
      return {tabs:[...node.querySelectorAll('[role=tab]')].map(b=>[b.ariaLabel,b.ariaSelected]),
        values:Object.fromEntries(names.map(k=>{const a=node.querySelector('[name="'+k+'"]');
          return [k,a?{value:a.type==='checkbox'?a.checked:a.value,disabled:a.disabled,visible:!!a.offsetWidth,
            label:a.ariaLabel,items:a.options?[...a.options].map(o=>o.value):undefined}:null]})),
        sample:preview&&{width:b.width,height:b.height,style:preview.getAttribute('style'),surface:preview.dataset.surface},
        alert:node.querySelector('[role=alert]')?.textContent};
    },setting,keys);
    d.note(tag,report);await shot(tag);return report;
  };
  const section=async(i=0,at=1)=>d.choose((await d.word()).sections[i].startBlockIndex,at);
  const clickTab=t=>d.click(setting+' [role=tab][aria-label='+q(t)+']');
  const setup=async(t,idx=0)=>{
    await section(idx);await d.tab('layout');await d.button('页面设置');await d.observe(setting);
    if(t)await clickTab(t);
  };
  const cancel=async()=>{await d.click(setting+' '+button('取消'));await context.until(()=>context.evaluate('!document.querySelector('+q(setting)+')'),'cancelled')};
  const fill=async obj=>{for(const [n,v] of Object.entries(obj))await d.fill(n,v);await d.idle()};
  const escape=()=>d.press('Escape','Escape',27);
  const depth=async()=>(await d.status()).cursor;
  return {...d,check,shot,get,draft,section,clickTab,setup,fill,cancel,escape,depth};
};

export async function nlPaper(c){
  const d=await scene(c,'nl-paper',paper),keys=['pageWidth','pageHeight','paperSize','orientation','scope'];
  await d.section();await d.action('layout','纸张大小','其他纸张大小','open');
  const initial=await d.draft('paper',keys);
  assert.ok(initial.tabs.some(([n,v])=>n==='纸张'&&v==='true'));
  assert.equal(initial.values.scope.value,'one');
  assert.ok(initial.values.pageWidth.label.includes('厘米')&&initial.values.pageHeight.label.includes('厘米'));
  await d.fill({pageWidth:2,pageHeight:25});
  const n=await d.depth();await d.click(setting+' button[type=submit]');
  const err=await d.draft('invalid',keys);assert.ok(err.alert);assert.equal(await d.depth(),n);
  await d.fill({pageWidth:19.5,pageHeight:26});
  const custom=await d.draft('custom',keys);
  assert.equal(custom.values.paperSize.value,'custom');close(custom.sample.width/custom.sample.height,19.5/26,.01);
  await d.fill({paperSize:'21/29.7'});await d.clickTab('页边距');await d.fill({orientation:'landscape'});
  const preset=await d.draft('landscape',keys);
  assert.equal(preset.values.pageWidth.value,'29.7');assert.equal(preset.values.pageHeight.value,'21');
  close(preset.sample.width/preset.sample.height,29.7/21,.01);
  const {after}=await d.edit('apply',d.submit);
  const [s]=after.sections;close(s.pageLayout.width,pt(29.7));close(s.pageLayout.height,pt(21));
  assert.equal(s.pageLayout.orientation,'landscape');assert.deepEqual(after.sections.slice(1).map(s=>s.pageLayout),d.original.sections.slice(1).map(s=>s.pageLayout));
  assert.deepEqual(content(after),content(d.original));await d.cold('paper');d.finish('T167');
}

export async function nlDeleteOnly(c){
  const d=await scene(c,'nl-delete-only',book);
  await d.section();await d.tab('layout');
  const s=ribbon+button('删除本节');
  await d.observe(s+':disabled');d.note('single',{disabled:true,sections:d.original.sections.length});
  await d.shot('single');assert.equal(d.original.sections.length,1);
  assert.equal(await d.depth(),0);d.finish('T190');
}
export async function nlDeleteSections(c){
  const d=await scene(c,'nl-delete-sections',mixed);
  await d.section();await d.tab('layout');await d.observe(ribbon+button('删除本节')+':disabled');
  d.note('first',{disabled:true});await d.shot('first');
  const first=d.original.sections[0],last=d.original.sections.at(-1);
  await d.action('layout','删除分节符','合并并保留后节版式','merge-choices');
  await c.until(async()=>await d.depth()===1,'first boundary merged');
  const merged=await d.word();assert.deepEqual(content(merged),content(d.original));
  assert.equal(merged.sections[0].pageLayout.width,d.original.sections[1].pageLayout.width);assert.equal(merged.sections.length,2);
  d.note('merged',{merged:project(merged),first:first.pageLayout});await d.shot('merged');
  await d.travel('撤销',0,d.original);await d.travel('重做',1,merged);await d.travel('撤销',0,d.original);
  const command='删除第 3 节及其正文';
  await d.section(2);await d.action('layout','删除本节','取消','cancel');
  assert.equal(await d.depth(),0);assert.deepEqual(content(await d.word()),content(d.original));
  await d.section(2);
  const {after}=await d.edit('remove',()=>d.action('layout','删除本节',command,'confirm'));
  assert.equal(after.sections.length,2);assert.deepEqual(content(after),content(d.original).slice(0,last.startBlockIndex));
  assert.deepEqual(after.sections.map(s=>s.pageLayout),d.original.sections.slice(0,-1).map(s=>s.pageLayout));
  await d.cold('removed');d.finish('T190');
}


async function layout(context,tidal){
  const d=await scene(context,tidal?'nl-layout-linked':'nl-layout',tidal?linked:mixed);
  const keys=['sectionStart','firstPage','oddEven','verticalAlignment','headerDistance','footerDistance','scope'];
  const index=tidal?1:2;
  const before=d.original.sections[index];
  const originalLinks=stories(d.original);
  d.note('original-links',{originalLinks});
  if(tidal)assert.ok(originalLinks[1].some(s=>s[1]));
  const trials=tidal?[['continuous','bottom'],['oddPage','center']]:[['evenPage','center'],['continuous','both'],['nextPage','bottom'],['oddPage','top']];
  for(const [start,align] of trials){
    await d.setup('版式',index);
    const first=!(await d.word()).sections[index].differentFirstPage;
    const even=!(await d.word()).evenAndOddHeaders;
    await d.fill({sectionStart:start,firstPage:first,oddEven:even,verticalAlignment:align,headerDistance:1.4,footerDistance:1.6});
    const data=await d.draft(start+'-draft',keys);assert.equal(data.values.scope.value,'one');
    const {after,paper}=await d.edit(start,d.submit);
    const s=after.sections[index],l=s.pageLayout;
    assert.equal(l.sectionStart??'nextPage',start);assert.equal(l.verticalAlignment??'top',align);
    close(l.headerDistance,pt(1.4));close(l.footerDistance,pt(1.6));
    assert.equal(!!s.differentFirstPage,first);assert.equal(!!after.evenAndOddHeaders,even);
    assert.deepEqual(content(after),content(d.original));assert.deepEqual(stories(after),originalLinks);
    assert.deepEqual(after.sections[0].pageLayout,d.original.sections[0].pageLayout);
    const current=paper.find(p=>p.section===s.id&&!p.blank);const lines=await d.pieces(after.blocks[before.startBlockIndex]);
    d.note(start+'-geometry',{links:stories(after),first,even,lines,current});
    if(start==='oddPage'||start==='evenPage')assert.equal(current.n%2,start==='oddPage'?1:0);
  }
  const saved=await d.cold('layout');assert.deepEqual(stories(saved.w),originalLinks);
  d.finish('T168');
}
export const nlLayout=c=>layout(c,false);
export const nlLayoutLinked=c=>layout(c,true);


const navTab=k=>'[data-word-nav-tab='+q(k)+']';
const nav='.word-navigation-find';
async function navigation(c,contents){
  const d=await scene(c,contents?'nl-chapter-toc':'nl-chapter',contents?toc:book);
  await d.choose(0,1);await d.tab('layout');await d.button('章节导航');
  await d.observe(navTab('sections')+'[aria-pressed=true]');
  for(const name of ['sections','bookmarks','outline']){
    await d.click(navTab(name));
    const data=await d.check(sel=>{const sidebar=document.querySelector(sel).closest('.office-side');return {
      main:sidebar.innerText,buttons:[...sidebar.querySelectorAll('button')].filter(b=>b.offsetWidth).map(b=>[b.ariaLabel,b.disabled])
    }},navTab(name));
    d.note(name,data);await d.shot(name);
  }
  const index=contents?d.original.blocks.findIndex((p,i)=>i>4&&p.text&&(p.styleId?.startsWith('Heading')||p.outlineLevel!=null)):3;
  assert.ok(index>0);
  const p=d.original.blocks[index],find='设备交接';
  const xml=strFromU8(unzipSync(readFileSync(join(c.project,contents?toc:book)))['word/document.xml']);
  // Count matching cells too. D008 has five direct paragraph hits and two cell hits.
  const total=[...xml.matchAll(/<w:p(?:\s[^>]*?)?>([\s\S]*?)<\/w:p>/g)]
    .reduce((n,m)=>n+m[1].replace(/<[^>]*>/g,'').split(find).length-1,0);
  const links=async()=>{
    const out=await d.check(sel=>[...document.querySelector(sel).closest('.office-side').querySelectorAll('[role=treeitem]')].map(n=>[n.textContent,n.ariaLabel,n.getAttribute('aria-level')]),navTab('outline'));
    d.note('titles',{out});return out;
  };
  assert.ok(q(await links()).includes(p.text));
  if(!contents){
    await d.click(navTab('find'));await d.click(nav+' input[type=search]');await d.typing(find);
    const read=async()=>d.check(s=>({count:Number(document.querySelector(s+' output').dataset.matches),
      entries:[...document.querySelectorAll(s+' .word-find-hit')].map(n=>n.textContent),
      current:document.querySelector(s+' [aria-selected=true]')?.dataset.result}),nav);
    d.note('count',{total,read:await read(),input:await d.get(nav+' input')});await d.shot('counts');
    await c.until(async()=>(await read()).count===total,'all matches');
    const results=await read();assert.equal(results.entries.length,total);d.note('query',{total,results});await d.shot('hits');
    const ids=[],cells=[];
    for(let i=0;i<total;i++){
      await d.click(nav+' '+button('下一处匹配'));
      const cursor=await d.check(()=>{
        const n=getSelection().focusNode,p=n?.parentElement?.closest('[data-paragraph]');
        return {id:p?.dataset.paragraph,cell:!!p?.closest('td'),text:getSelection().toString(),page:p?.closest('[data-document-page]')?.dataset.documentPage};
      });
      (cursor.cell?cells:ids).push(cursor.id);d.note('hit-'+i,{cursor,results:await read()});assert.equal(cursor.text,find);
      assert.equal(+(await read()).current,i+1);
    }
    assert.equal(cells.length,2);assert.deepEqual(ids,d.original.blocks.filter(p=>p.text?.includes(find)).map(p=>p.id));
    await d.click(nav+' '+button('替换'));await d.observe('.word-advanced-find[aria-label="查找和替换"]');
    await d.shot('replacement');await d.click('.word-advanced-find '+button('关闭'));await d.click(navTab('outline'));
  }
  const next='改'+p.text;
  await d.choose(index,0);
  const {after}=await d.edit('rename',()=>d.typing('改'));assert.equal(after.blocks[index].text,next);
  await d.click(navTab('outline'));const titles=await links();assert.ok(q(titles).includes(next));
  const heading=await d.check((sel,target)=>{
    const nodes=[...document.querySelector(sel).closest('.office-side').querySelectorAll('[role=treeitem]')];
    const row=nodes.find(n=>n.textContent.includes(target)||n.ariaLabel?.includes(target));row.scrollIntoView({block:'nearest'});
    return [row.className,row.outerHTML.slice(0,285),row.ariaLabel];
  },navTab('outline'),next);
  d.note('relocate',{heading});await d.shot('relocate');
  if(heading[2])await d.click('[role=treeitem][aria-label='+q(heading[2])+']');
  await d.cold('navigation');d.finish('T189');
}
export const nlChapter=c=>navigation(c,false);
export const nlChapterToc=c=>navigation(c,true);

const borderKeys=['bmode','bwidth','bstyle','art','scope','paragraphScope','shadingScope'];
const borderOpen=async(d,idx=0)=>{
  await d.section(idx);await d.tab('layout');await d.button('页面边框');await d.observe(setting+'[aria-label="边框和底纹"]');
};
const edges=async d=>d.check(sel=>[...document.querySelectorAll(sel)].map(p=>{
  const node=p.querySelector('.word-page-border');if(!node)return null;
  const box=node.getBoundingClientRect(),page=p.getBoundingClientRect();return {layer:node.dataset.wordBorderLayer,offset:node.dataset.wordPageBorder,
    style:node.style.cssText,top:box.top-page.top,left:box.left-page.left,z:getComputedStyle(node).zIndex,
    edges:[...node.querySelectorAll('[data-word-page-border-art]')].map(n=>[n.dataset.wordPageBorderArt,n.style.backgroundImage])};
}),page);
async function box(d){
  await d.fill({bmode:'box',bwidth:'1.5',bcolor:'#234b76',bstyle:'double',scope:'firstPage'});
  for(const side of ['top','bottom','left','right']){
    const selector=setting+' [data-side='+side+']';
    await d.click(selector);assert.equal(await d.get(ctrl('bmode')),'custom');
    const draft=await d.draft(side,['b'+side,'bmode']);assert.equal(draft.values['b'+side].value,false);
    await d.click(selector);assert.equal(await d.get(ctrl('bmode')),'box');
  }
}
export async function nlBorders(c){
  const d=await scene(c,'nl-borders',book);
  await borderOpen(d);const initial=await d.draft('entry',borderKeys);
  assert.deepEqual(initial.tabs,[['边框','false'],['页面边框','true'],['底纹','false']]);
  assert.equal(+initial.values.bwidth.value,.5);assert.equal(initial.values.art.value,'');
  await d.clickTab('边框');await d.fill({pmode:'box',pcolor:'#cc2244'});const text=await d.draft('paragraph',borderKeys);
  assert.equal(text.values.paragraphScope.value,'paragraph');assert.equal(text.sample.surface,'p');
  await d.clickTab('底纹');await d.fill({fill:'#fbeed1'});const shade=await d.draft('shade',borderKeys);
  assert.equal(shade.values.shadingScope.value,'paragraph');assert.ok(shade.sample.style.includes('251, 238, 209'));
  await d.clickTab('页面边框');await d.cancel();assert.equal(await d.depth(),0);
  await borderOpen(d);await box(d);const orig=project(d.original);
  for(const scope of ['firstPage','notFirstPage','clear']){
    if(scope!=='firstPage'){
      await borderOpen(d);
      if(scope==='clear')await d.fill({bmode:'none'});else await d.fill({scope});
    }
    const {after}=await d.edit(scope,d.submit);assert.deepEqual(project(after).blocks,orig.blocks);
    const paper=await edges(d);d.note(scope+'-edges',{paper});
    assert.deepEqual(paper.map(Boolean),paper.map((_,i)=>scope==='firstPage'?i===0:scope==='notFirstPage'?i>0:false));
    if(scope!=='clear'){
      assert.equal(after.sections[0].pageLayout.pageBorders.display,scope);
      assert.ok(paper.find(Boolean).style.includes('35, 75, 118'));
    }
  }
  await d.cold('cleared');d.finish('T171','T172');
}


const format=(w,i)=>w.blocks[i].paragraphFormat??{};
const layoutTab=ribbon+'[data-office-tab="paragraph-layout"][aria-selected=true]';
const paragraphGrip='.word-paragraph-overlay:not([hidden]) .word-paragraph-grip:not([hidden])';
const handle=side=>'[data-word-layout-handle='+q(side)+']:not([hidden])';
async function paragraphLayout(d){
  await d.click(paragraphGrip);await d.click('.word-paragraph-actions '+button('段落布局'));await d.observe(layoutTab);
}
const distances=async d=>d.check(()=>({
  fields:Object.fromEntries([...document.querySelectorAll('.document-ribbon:not([hidden]) .word-layout-distance')].map(el=>[el.ariaLabel,el.valueAsNumber])),
  ruler:Object.fromEntries([...document.querySelectorAll('.word-indent-handle')].map(el=>[el.dataset.wordIndent,{pt:Number(el.getAttribute('aria-valuenow')),x:el.style.left,visible:!!el.offsetWidth}])),
  handles:Object.fromEntries([...document.querySelectorAll('[data-word-layout-handle]')].map(el=>[el.dataset.wordLayoutHandle,el.title])),
  owner:document.querySelector('[data-word-layout-paragraph]')?.dataset.wordLayoutParagraph,
  marks:document.querySelectorAll('.word-paragraph-band').length,
}));
export async function nlHandles(c){
  const d=await scene(c,'nl-handles',para),p=d.original.blocks[2];
  if(await c.evaluate('document.querySelector(".office-ruler").hidden'))await d.command('标尺');
  await d.choose(2,2);await paragraphLayout(d);
  const move=async(side,x,y,cancel=false)=>{
    const selector=handle(side);await d.observe(selector);const from=await c.mousePoint(selector),to={x:from.x+x,y:from.y+y};
    const send=(type,at)=>c.call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await send('mousePressed',from);await send('mouseMoved',to);await d.observe('.word-layout-value:not([hidden])');
    const preview=await c.evaluate('document.querySelector(".word-layout-value").textContent');await d.shot(side+(cancel?'-escape':'-drag'));
    d.note(side+'-pointer',{from,to,preview,cancel});
    if(cancel)await d.escape();
    await send('mouseReleased',to);await d.idle();
    assert.equal(await c.evaluate('document.querySelector(".word-layout-value").hidden'),true);
  };
  for(const [side,label,ruler,x,y] of [
    ['leftIndent','整体左缩进','left',24,0],['rightIndent','右缩进','right',-16,0],
    ['firstLineIndent','首行缩进','first',16,0],['hangingIndent','悬挂缩进','hanging',28,0],
    ['spaceBefore','段前距',null,0,12],['spaceAfter','段后距',null,0,16],
  ]){
    const before=await distances(d);
    const {after}=await d.edit(side,()=>move(side,x,y));
    await d.observe(layoutTab);const now=await distances(d),fmt=format(after,2);
    d.note(side+'-numbers',{before,now,fmt});assert.equal(now.owner,p.id);
    const value=now.fields[label+' (pt)'];
    close(value,before.fields[label+' (pt)']+Math.abs(x||y)*.75,.15);
    if(ruler){assert.ok(now.ruler[ruler].visible);close(now.ruler[ruler].pt,value,.05)}
    else close(value,fmt[side]);
    assert.deepEqual(content(after),content(d.original));
  }
  await d.click(ribbon+button('关闭段落布局'));await d.cold('six',true);
  await d.choose(2,2);const n=await d.depth(),saved=project(await d.word());
  await d.typing('跨页段落测试保留中英文、标点及数字 7。'.repeat(200));await c.until(async()=>await d.depth()===n+1,'long paragraph');
  const fragment=block(p)+'[data-word-fragment-start]';await d.observe(fragment);
  await d.check(s=>document.querySelector(s).scrollIntoView({block:'start'}),fragment);await d.idle();
  await d.clickGlyph(fragment,2);await paragraphLayout(d);
  const snapshots=async()=>({paper:await d.pieces(p),measure:await distances(d),cursor:await d.cursor(),depth:await d.depth(),hash:hash(project(await d.word()))});
  const a=await snapshots();assert.ok(a.measure.marks>=2);assert.ok(a.paper.length>1);
  await move('spaceBefore',430,22,true);const b=await snapshots();d.note('cancelled',{a,b});
  assert.deepEqual(a,b);await d.shot('unchanged');await d.click(ribbon+button('关闭段落布局'));
  await d.history('撤销');await c.until(async()=>await d.depth()===n&&(await d.pageState()).length===d.initial.length,'remove temporary text and repaginate');assert.deepEqual(project(await d.word()),saved);d.note('rolled-back',{sameAsReopened:true,paper:await d.pageState()});
  d.finish('T388');
}
export async function nlCompact(c){
  const d=await scene(c,'nl-compact',para);await d.choose(2,1);await paragraphLayout(d);
  for(const [name,amount,space] of [['宽松',1.5,6],['紧凑',1,0]]){
    const {after}=await d.edit(name,()=>d.button(name));await d.observe(layoutTab);
    const s=format(after,2),info=await distances(d);d.note(name+'-summary',{s,info});
    assert.equal(s.spaceBefore??0,space);assert.equal(s.spaceAfter??0,space);assert.equal(s.lineSpacing,amount);
    assert.equal(s.lineRule,'auto');assert.deepEqual(content(after),content(d.original));
  }
  const n=await d.depth();await d.click(ribbon+button('关闭段落布局'));
  assert.equal(await d.depth(),n);await d.cold('compact');d.finish('T387');
}


const lineBoxes=(d,p)=>d.check(s=>{
  const nodes=[...document.querySelectorAll(s)];
  return nodes.map(n=>{
    const r=document.createRange();r.selectNodeContents(n);
    const boxes=[...r.getClientRects()].map(b=>[b.top,b.width,b.height].map(x=>Math.round(x*10)/10));
    return {lines:new Set(boxes.filter(r=>r[1]>1).map(r=>r[0])).size,box:boxes.slice(0,4),
      height:n.getBoundingClientRect().height,grid:n.dataset.wordGridPitch,line:getComputedStyle(n).lineHeight,
      spacing:getComputedStyle(n.querySelector('span')??n).letterSpacing};
  });
},block(p));
export async function nlGrid(c){
  const d=await scene(c,'nl-grid',grid),first=d.original.sections[1].startBlockIndex,p=d.original.blocks[first];
  const base=await lineBoxes(d,p);d.note('base',{base});
  const outcomes=[];
  for(const [type,change] of [['default',{}],['lines',{pitch:26}],['linesAndChars',{lines:20,characters:14}]]){
    await d.setup('文档网格',1);await d.fill({grid:type,...change});
    const draft=await d.draft(type+'-draft',['grid','lines','pitch','characters','charSpace']);
    assert.equal(draft.values.pitch.disabled,type==='default');assert.equal(draft.values.lines.disabled,type==='default');
    assert.equal(draft.values.characters.disabled,type!=='linesAndChars');assert.equal(draft.values.charSpace.disabled,type!=='linesAndChars');
    const {after}=await d.edit(type,d.submit);const actual=after.sections[1].pageLayout.grid;
    const geometry=await lineBoxes(d,p);outcomes.push(geometry);
    d.note(type+'-layout',{actual,geometry});
    assert.equal(actual?.type??'default',type);
    if(type!=='default')close(actual.linePitch,+draft.values.pitch.value);
    assert.deepEqual(content(after),content(d.original));
    assert.deepEqual(after.sections[0].pageLayout,d.original.sections[0].pageLayout);
  }
  assert.ok(outcomes[2][0].lines>outcomes[0][0].lines);
  await d.cold('grid');d.finish('T169');
}
export async function nlColumns(c){
  const d=await scene(c,'nl-columns',cols);
  const p=await d.choose(1,2);await d.select(block(p),block(p),4,p.text.length-3);
  await d.action('layout','分栏','更多分栏','columns');
  await d.fill({count:2,equal:false,separator:true,s0:16,w0:130,w1:550});
  const keys=['count','equal','separator','s0','w0','w1','scope'];
  const invalid=await d.draft('bad',keys);assert.equal(invalid.values.scope.value,'selection');
  await d.click(setting+' button[type=submit]');const error=await d.draft('rejected',keys);
  assert.equal(await d.depth(),0);assert.ok(error.alert);
  const l=d.original.sections[0].pageLayout;
  const room=l.width-l.margins.left-l.margins.right-(l.gutter??0);
  await d.fill({w1:room-146});await d.draft('ready',keys);
  const {after}=await d.edit('columns',d.submit);
  const applied=after.sections[1].pageLayout.columns;
  assert.equal(applied.count,2);assert.equal(applied.separator,true);
  close(applied.items[0].width,130);close(applied.items[0].spacing,16);close(applied.items[1].width,room-146);
  d.note('selection',{applied,room,parts:after.sections.map(s=>content(after).slice(s.startBlockIndex,s.endBlockIndex))});
  assert.equal(content(after).join(''),content(d.original).join(''));assert.equal(after.sections.length,d.original.sections.length+2);
  assert.equal(after.blocks[after.sections[1].startBlockIndex].text,p.text.slice(4,-3));
  await d.cold('columns');d.finish('T170');
}
export async function nlOutline(c){
  const d=await scene(c,'nl-outline',grid);
  const index=d.original.sections[1].startBlockIndex,p=d.original.blocks[index];
  await d.choose(2,1);await paragraphLayout(d);
  for(const title of ['显示网格线','与网格对齐']){
    const selector=ribbon+button(title)+':disabled';await d.observe(selector);
    const reason=await d.check(s=>document.querySelector(s).getAttribute('aria-description'),selector);
    assert.ok(reason.includes('网格'));d.note('disabled',{title,reason});
  }
  await d.shot('unavailable');await d.click(ribbon+button('关闭段落布局'));
  await d.choose(index,1);await paragraphLayout(d);const original=await d.depth();
  await d.button('显示网格线');await d.observe('[data-word-show-grid]');assert.equal(await d.depth(),original);await d.shot('guides');
  await d.button('显示网格线');assert.equal(await d.depth(),original);
  const result=await d.edit('snap',()=>d.button('与网格对齐'));
  assert.notEqual(format(result.after,index).snapToGrid!==false,format(d.original,index).snapToGrid!==false);
  const select=ribbon+'select[aria-label="大纲级别"]';
  await d.observe(select);
  const {after}=await d.edit('level',()=>d.check(s=>{
    const e=document.querySelector(s);e.value='1';e.dispatchEvent(new Event('change',{bubbles:true}));
  },select));
  assert.equal(after.blocks[index].outlineLevel,1);
  await d.click(ribbon+button('关闭段落布局'));await d.tab('layout');await d.button('章节导航');await d.click(navTab('outline'));
  const row='.word-heading-tree [data-word-heading='+q(p.id)+'][aria-level="2"]';
  await d.observe(row);await d.shot('tree');await d.click(row);
  await d.cold('outline');d.finish('T389');
}


const pop='.form-popover';
const submitForm=d=>d.click(pop+' button[type=submit]');
async function form(d,title,values,tag){
  await d.tab('layout');await d.button(title);await d.observe(pop+' form');
  const inputs=await d.check((selector,values)=>{
    const node=document.querySelector(selector);
    for(const [label,value] of Object.entries(values)){
      const ctrl=node.querySelector('[aria-label="'+label+'"]');
      if(!ctrl||ctrl.disabled) throw new Error(label);
      ctrl.value=String(value);
      for(const name of ['input','change'])ctrl.dispatchEvent(new Event(name,{bubbles:true}));
    }
    return Object.fromEntries([...node.querySelectorAll('input,select')].map(x=>[x.ariaLabel,{val:x.value,disabled:x.disabled,valid:x.checkValidity()}]));
  },pop+' form',values);
  d.note(tag+'-form',{inputs});await d.shot(tag+'-form');return inputs;
}
async function preview(d,selector,tag){
  const area='dialog.word-print-preview[open] .word-print-sheets .word-print-paper[data-word-print-page]';
  await d.click('.office-file-menu');await d.click('[role=menuitem][aria-label="打印预览"]');await d.observe(area);
  const entries=await d.check((s,q)=>[...document.querySelectorAll(s)].flatMap((p,i)=>[...p.querySelectorAll(q)].map(n=>{
    n.scrollIntoView({block:'center'}); const path=n.querySelector('path');
    return {i,stroke:path?.getAttribute('stroke'),count:path?.getAttribute('d')?.split('M').length-1,text:n.textContent,style:n.getAttribute('style')};
  })),area,selector);
  d.note(tag+'-preview',{entries});await d.shot(tag+'-preview');await d.click('.word-print-preview[open] '+button('关闭'));await d.idle();return entries;
}
export async function nlManuscript(c){
  const d=await scene(c,'nl-manuscript',grid),idx=d.original.sections[1].startBlockIndex+1;
  const title='稿纸与网格';
  await d.choose(idx,2);await form(d,title,{'网格类型':'manuscript','稿纸行数':24,'稿纸列数':20,'稿纸颜色':'#297a56','稿纸文字方向':'tbRl','稿纸页面方向':'portrait'},'sheet');
  const {after}=await d.edit('sheet',()=>submitForm(d));const src=d.original.sections[1].pageLayout,l=after.sections[1].pageLayout;
  assert.equal(l.grid.type,'linesAndChars');assert.equal(l.textDirection,'tbRl');assert.ok(l.grid.linePitch>0);
  assert.deepEqual(content(after),content(d.original));assert.deepEqual(after.sections[0].pageLayout,d.original.sections[0].pageLayout);
  await d.cold('sheet',true);
  const sheet='svg[data-word-manuscript-grid="20x24"]';await d.observe(page+' '+sheet);
  const entries=await preview(d,sheet,'sheet');assert.ok(entries.length&&entries.every(x=>x.stroke.toUpperCase()==='#297A56'&&x.count===46));
  await c.until(()=>d.check(()=>!document.querySelector('.word-print-preview[open]')),'return from manuscript print preview');
  await d.tab('layout');
  await d.check(s=>{document.querySelector(s).scrollIntoView({block:'center',behavior:'instant'});return true},block(d.original.blocks[idx]));
  await d.idle();
  await d.choose(idx,2);await form(d,title,{'网格类型':'default'},'plain');
  const reverted=(await d.edit('plain',()=>submitForm(d))).after.sections[1].pageLayout;
  assert.ok(!reverted.grid);assert.equal(reverted.orientation,src.orientation);assert.equal(reverted.textDirection??'lrTb',src.textDirection??'lrTb');
  assert.equal(await d.check(s=>document.querySelectorAll(s).length,sheet),0);
  await d.cold('plain');d.finish('T178');
}


export async function nlLineHeight(c){
  const d=await scene(c,'nl-line-height',para),p=await d.choose(0,2),title='设置行高';
  const bad=await form(d,title,{'行高（pt）':-1},'negative');assert.equal(bad['行高（pt）'].valid,false);
  await submitForm(d);await d.observe(pop+' input:invalid');assert.equal(await d.depth(),0);
  await d.shot('invalid');await d.escape();
  const boxes=[];
  for(const rule of ['exact','atLeast']){
    await d.choose(0,1);await form(d,title,{'规则':rule,'行高（pt）':12},rule);
    const {after}=await d.edit(rule,()=>submitForm(d));
    const f=format(after,0);assert.equal(f.lineRule,rule);assert.equal(f.lineSpacing,12);
    assert.deepEqual(project(after).blocks.slice(1),project(d.original).blocks.slice(1));
    const box=await lineBoxes(d,p);boxes.push(box);
    d.note(rule+'-lines',{box,f});await d.choose(0,2);await d.tab('home');await d.button('段落设置');
    const check=await d.draft(rule+'-echo',['lineRule','lineSpacing']);
    assert.equal(check.values.lineRule.value,rule);assert.equal(+check.values.lineSpacing.value,12);await d.cancel();
  }
  assert.ok(boxes[1][0].height>boxes[0][0].height);await d.cold('height');d.finish('T188');
}
export async function nlTextFlow(c){
  const d=await scene(c,'nl-text-flow',typography,w=>({...project(w),boxes:w.blocks.flatMap(b=>b.runs?.filter(r=>r.image?.box).map(r=>r.image.box.direction)??[])}));
  // D084 has two sections but no table or text box. Insert both on the test copy and undo each before section edits.
  for(const scope of ['cell','box']){
    await d.choose(0,2);await d.tab('insert');
    const n=await d.depth();
    if(scope==='cell'){
      await d.button('表格');await d.click('.word-table-picker [aria-label="2 行 × 2 列"]');
      await d.observe(page+' td p');await d.click(page+' td p');
    }else{
      await d.button('插入文本框');await d.observe('[data-word-place-text-box]');
      const a=await d.check(s=>{const p=document.querySelector(s);p.scrollIntoView({block:'start'});const r=p.getBoundingClientRect();return {x:r.left+360,y:r.top+220}},page);
      const b={x:a.x+150,y:a.y+77};
      for(const [type,point] of [['mousePressed',a],['mouseMoved',b],['mouseReleased',b]])await c.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
      await d.observe(page+' [data-word-box-paragraph]');
    }
    await c.until(async()=>await d.depth()===n+1,'temporary '+scope);
    await d.tab('layout');await d.observe(ribbon+button('文字方向')+':disabled');
    d.note(scope+'-scope',{disabled:true,body:project(await d.word()).sections});await d.shot(scope+'-disabled');
    await d.history('撤销');await c.until(async()=>await d.depth()===n,'remove '+scope);
    assert.deepEqual(project(await d.word()),project(d.original));
  }
  for(const [key,label] of [['tbRl','竖排'],['tbRlV','竖排（西文直立）'],['btLr','将所有文字旋转 270°'],['tbLrV','竖排（从左向右）'],['lrTbV','中文字符逆时针旋转 90°'],['lrTb','横排']]){
    await d.idle();await d.section(0,2);const {after}=await d.edit(key,()=>d.action('layout','文字方向',label,key+'-choices'));
    assert.equal(after.sections[0].pageLayout.textDirection??'lrTb',key);
    assert.deepEqual(after.sections[1],d.original.sections[1]);assert.deepEqual(project(after).blocks,project(d.original).blocks);
    const flow=await d.check(sel=>{
      const p=document.querySelector(sel),s=getComputedStyle(p);
      const glyphs=[...document.querySelectorAll('.word-east-turned-glyph')].map(n=>[n.textContent,getComputedStyle(n).transform]);
      return {mode:s.writingMode,orientation:s.textOrientation,glyphs};
    },block(d.original.blocks[0]));
    d.note(key+'-text',{flow,layout:after.sections.map(s=>s.pageLayout.textDirection),geometry:await lineBoxes(d,d.original.blocks[0])});
    if(key==='tbRl')assert.equal(flow.orientation,'sideways');
    if(key==='btLr')assert.equal(flow.mode,'sideways-lr');
    if(key==='lrTbV'){
      assert.ok(flow.glyphs.some(([text,transform])=>text&&transform.includes('0, -1, 1, 0')));
      await d.cold('rotated',true);
    }
  }
  await d.cold('flow');d.finish('T164');
}
const lineNos=d=>d.check(s=>[...document.querySelectorAll(s)].map(n=>{
  const p=n.closest('.office-page'),a=p.getBoundingClientRect(),b=n.getBoundingClientRect();
  return [+p.dataset.documentPage,+n.dataset.wordLineNumber,n.dataset.wordLineSource,b.left-a.left,b.top-a.top,b.right-a.left,a.width,a.height];
}),page+' [data-word-line-number]');
export async function nlLineNos(c){
  const d=await scene(c,'nl-line-nos',numbered);
  for(const [key,text] of [['continuous','连续'],['newPage','每页重新开始'],['newSection','每节重新开始']]){
    await d.section();const {after}=await d.edit(key,()=>d.action('layout','行号',text,key+'-choices'));
    const marks=await lineNos(d);
    d.note(key+'-line',{marks});assert.equal(after.sections[0].pageLayout.lineNumbering.restart,key);
    assert.ok(new Set(marks.map(m=>m[0])).size>=2);
    marks.forEach(([n,v],i)=>assert.equal(v,i===0||key==='newPage'&&marks[i-1][0]!==n?1:marks[i-1][1]+1));
  }
  await d.section();const opts={'起始行号':8,'行号显示间隔':2,'行号与正文间距（pt）':16,'行号重启位置':'continuous'};
  const prior=await lineNos(d);await form(d,'行号设置',opts,'cancel');await d.escape();
  assert.deepEqual(await lineNos(d),prior);
  await form(d,'行号设置',opts,'custom');const {after}=await d.edit('custom',()=>submitForm(d));
  const actual=after.sections[0].pageLayout.lineNumbering,marks=await lineNos(d);d.note('adjusted',{actual,marks});
  assert.equal(actual.start,7);assert.equal(actual.distance,16);assert.equal(actual.countBy,2);assert.equal(marks[0][1],8);
  assert.ok(marks.every(([,v,,x,y,r,w,h],i)=>v===8+i*2&&x>0&&r<w&&y>0&&y<h));
  await d.cold('lines');assert.deepEqual(await lineNos(d),marks);d.finish('T179');
}


export async function nlLineExceptions(c){
  const d=await scene(c,'nl-line-exceptions',numbered);
  const suppress='当前段落取消行号',empty='空行取消行号';
  await d.section();await d.tab('layout');await d.observe(ribbon+button(empty)+':disabled');await d.shot('no-blank');
  await d.edit('continuous',()=>d.action('layout','行号','连续','choices'));
  const check=async(tag,w,indices)=>{
    const marks=await lineNos(d);
    d.note(tag+'-numbers',{marks,indices});
    assert.ok(marks.length>10&&marks.every((m,i)=>m[1]===i+1));
    const suppressed=w.blocks.flatMap((b,i)=>b.paragraphFormat?.suppressLineNumbers?[i]:[]);
    assert.deepEqual(suppressed,indices);
    assert.ok(indices.every(i=>!marks.find(m=>m[2]===w.blocks[i].id)));
  };
  await d.choose(3,2);await check('one',(await d.edit('one',()=>d.button(suppress))).after,[3]);
  for(const [key,indices] of [['mixed',[3,4,5]],['restore',[]]]){
    await d.select(block(d.original.blocks[3]),block(d.original.blocks[5]),2,5);
    await check(key,(await d.edit(key,()=>d.button(suppress))).after,indices);
  }
  const p=block(d.original.blocks[4]);await d.select(p,p,0,0);
  const {after}=await d.edit('split',()=>d.press('Enter','Enter',13));
  const i=after.blocks.findIndex(p=>p.type==='paragraph'&&!p.text);
  assert.ok(i>=0);await d.tab('layout');await check('empty',(await d.edit('empty',()=>d.button(empty))).after,[i]);
  await d.cold('numbering');d.finish('T180');
}
import {chooseWorkbenchTheme} from './check-docx-visual-desktop.mjs';
async function workbench(d,c,tag){
  const read=()=>d.check(s=>({theme:document.documentElement.dataset.theme,bg:[...document.querySelectorAll(s)].map(n=>getComputedStyle(n).backgroundColor)}),page);
  const saved=await read(),n=await d.depth();
  const readings=[];
  for(const mode of new Set([saved.theme==='light'?'dark':'light',saved.theme])){
    await chooseWorkbenchTheme(c,mode);await d.idle();
    const state=await read();readings.push(state);await d.shot(tag+'-'+mode);
    assert.equal(await d.depth(),n);assert.deepEqual(state.bg,saved.bg);
  }
  d.note(tag+'-appearance',{saved,readings});
}
export async function nlBackground(c){
  const d=await scene(c,'nl-background',theme,w=>({...project(w),gradient:w.pageBackgroundGradient})),palette='.word-font-palette[aria-label=背景] ';
  const paper=()=>d.check(s=>[...document.querySelectorAll(s)].map(n=>getComputedStyle(n).backgroundColor),page);
  const initial=await paper(),white=initial.map(()=>'rgb(255, 255, 255)');
  assert.notDeepEqual(initial,white);d.note('document-background',{initial,paint:project(d.original).background});
  for(const [id,opt] of [['solid',button('#FFC000')],['gradient','[data-word-gradient=A8CBEA]'],['theme','[data-word-theme-color=accent1]:not([data-word-tint]):not([data-word-shade])'],['clear',button('删除页面背景')]]){
    await d.section();await d.tab('layout');await d.button('背景');await d.observe(palette+opt);await d.shot(id+'-palette');
    const {after}=await d.edit(id,()=>d.click(palette+opt));
    const bg=await paper();d.note(id+'-paper',{bg,paint:project(after).background});
    if(id==='solid')assert.ok(bg.every(x=>x==='rgb(255, 192, 0)'));
    if(id==='gradient'){
      assert.deepEqual(after.pageBackgroundGradient,{endColor:'A8CBEA',angle:45});
      const gradient=()=>d.check(s=>getComputedStyle(document.querySelector(s)).backgroundImage,page);
      const start=await gradient();assert.ok(start.includes('135deg')&&start.includes('168, 203, 234'));
      const {xml}=await d.cold('gradient',true);
      assert.ok(xml.includes('type="gradient"')&&xml.includes('#A8CBEA'));assert.equal(await gradient(),start);
      d.note('native-fill',{start,gradient:after.pageBackgroundGradient});
    }
    if(id==='theme'){
      assert.ok(!after.pageBackgroundGradient);
      assert.equal(after.pageBackgroundTheme,'accent1');assert.notDeepEqual(bg,white);
      await workbench(d,c,'color');await d.cold('theme',true);
    }
    if(id==='clear'){assert.deepEqual(bg,white);assert.ok(!after.pageBackground&&!after.pageBackgroundTheme);await workbench(d,c,'white')}
  }
  await d.cold('clear');d.finish('T174');
}


export async function nlTheme(c){
  const d=await scene(c,'nl-theme',theme,w=>({...project(w),palette:w.themePalette,font:w.themeFonts}));
  const read=()=>d.check(s=>Object.fromEntries([2,3,4,6,7].map(i=>{
    const e=document.querySelector(s+' [data-paragraph="word:para:0000735'+i+'"] .word-run:not(:empty)');
    const style=getComputedStyle(e);return [i,[style.color,style.fontFamily]];
  })),page);
  await d.section();const original=await read();d.note('before',{original});
  const part=()=>unzipSync(readFileSync(join(c.project,theme)));
  const before=part();
  const {after}=await d.edit('forest',()=>d.action('layout','文档主题','山林','gallery'));
  const forest=await read();assert.equal(after.themePalette.colorName,'Forest');assert.equal(forest[2][0],'rgb(38, 104, 71)');
  assert.match(forest[2][1],/Georgia/u);assert.deepEqual(forest[7],original[7]);d.note('preset',{forest});
  await form(d,'主题颜色',{'颜色方案名称':'巡检','强调色 1':'#b44918'},'palette');
  await d.edit('palette',()=>submitForm(d));
  const paint=await read();assert.equal(paint[2][0],'rgb(180, 73, 24)');assert.notEqual(paint[6][0],forest[6][0]);assert.deepEqual(paint[7],original[7]);
  await form(d,'主题字体',{'字体方案名称':'单宽等距','正文西文字体':'Courier New'},'fonts');
  await d.edit('fonts',()=>submitForm(d));
  const final=await read();d.note('direct-and-theme',{paint,final});assert.match(final[3][1],/Courier New/u);assert.deepEqual(final[7],original[7]);
  await workbench(d,c,'styles');assert.deepEqual(await read(),final);
  await d.cold('theme');assert.deepEqual(await read(),final);
  const saved=part(),changed=Object.keys(saved).filter(k=>!before[k]||!Buffer.from(saved[k]).equals(Buffer.from(before[k])));
  assert.deepEqual(changed,['word/theme/theme1.xml']);d.note('changed',{changed});
  d.finish('T181');
}


import {writeFileSync} from 'node:fs';
import {collectDownloads} from './check-docx-theme-print-desktop.mjs';
import {createCanvas} from '@napi-rs/canvas';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
async function borderPdf(c,d,key){
  await c.evaluate('('+collectDownloads+')()');
  try{
    await d.tab('view');await d.click(ribbon+button('打印预览'));
    const dlg='dialog.word-print-preview[open]';
    const pdf=dlg+' [data-word-print-export-pdf]:enabled';await d.observe(pdf);
    await d.shot('art-preview');await d.click(pdf);
    await c.until(()=>c.evaluate('typeof window.docxThemePdf==="string"'),'PDF in test window');
    const bytes=Buffer.from(await c.evaluate('window.docxThemePdf'),'base64');
    assert.ok(bytes.subarray(0,5).equals(Buffer.from('%PDF-')));
    const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
    try{
      const pdf=await task.promise;assert.equal(pdf.numPages,3);
      const p=await pdf.getPage(1),viewport=p.getViewport({scale:2});
      const canvas=createCanvas(viewport.width,viewport.height),canvasContext=canvas.getContext('2d');
      await p.render({canvas,canvasContext,viewport}).promise;
      const text=(await p.getTextContent()).items.filter(i=>i.str).map(i=>[i.str,i.transform[4],viewport.height/2-i.transform[5]]);
      const image=canvasContext.getImageData(0,0,canvas.width,canvas.height);
      let minX=Infinity,minY=Infinity,maxX=0,maxY=0,pixels=0;
      for(let j=0;j<image.data.length;j+=4){
        const [r,g,b]=[image.data[j],image.data[j+1],image.data[j+2]];
        if(Math.max(r,g,b)-Math.min(r,g,b)<40)continue;
        const x=(j/4)%canvas.width/2,y=Math.floor(j/4/canvas.width)/2;
        minX=Math.min(x,minX);minY=Math.min(y,minY);maxX=Math.max(x,maxX);maxY=Math.max(y,maxY);pixels++;
      }
      const file=key+'-first.png',capture=canvas.toBuffer('image/png');
      if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,file),capture);
      d.note('art-pdf',{file,sha:createHash('sha256').update(capture).digest('hex'),pdfHash:createHash('sha256').update(bytes).digest('hex'),
        text,minX,minY,maxX,maxY,pixels,count:pdf.numPages});
      assert.ok(pixels>400);assert.ok(text.some(t=>t[0].includes('Art border apples')));
      assert.ok(text.some(t=>t[0].includes('Marker')));assert.ok(text.every(([,x,y])=>x>=minX&&y>=minY));
    }finally{await task.destroy()}
    await d.click(dlg+' '+button('关闭'));
  }finally{await c.evaluate('window.docxFinishTheme()')}
}
async function art(c,name,key){
  const d=await scene(c,key,name,w=>({...project(w),headers:w.sections.map(s=>s.headers?.map(h=>h.blocks?.map(p=>p.text)))}));
  const initial=await edges(d);d.note('native',{initial});
  assert.ok(initial.length===3&&initial.every(e=>e.edges.length===8));
  await borderOpen(d,1);const imported=await d.draft('imported',['art','artSize']);
  assert.equal(imported.values.art.value,'palmsColor');assert.equal(+imported.values.artSize.value,20);await d.cancel();
  await d.section();await d.action('layout','页眉页脚','页眉','headers');await d.observe('[data-word-story-active]');
  await d.edit('marker',()=>d.typing('Marker'));
  await d.button('返回正文');
  await borderOpen(d);
  const keys=[...borderKeys,'artSize'];
  const entry=await d.draft('entry',keys);
  assert.equal(entry.values.art.value,'apples');assert.equal(+entry.values.artSize.value,20);
  assert.equal(entry.values.bwidth.disabled,true);
  const child=setting+'[aria-label="选项…"]';
  const options=async()=>{await d.click(setting+' '+button('选项…'));await d.observe(child)};
  await options();assert.equal(await d.get(ctrl('offset')),'page');await d.fill({offset:'text',gaptop:11,front:false});
  await d.shot('pending');await d.click(child+' '+button('取消'));
  await options();assert.equal(await d.get(ctrl('offset')),'page');assert.equal(+await d.get(ctrl('gaptop')),20);
  await d.fill({offset:'text',gaptop:9,gapbottom:7,gapleft:10,gapright:12,front:false});
  await d.shot('behind');await d.click(child+' button[type=submit]');
  await d.fill({artSize:12,scope:'firstPage'});await d.draft('scaled',keys);
  const {after}=await d.edit('apply',d.submit);
  const border=after.sections[0].pageLayout.pageBorders;
  assert.equal(border.zOrder,'back');assert.equal(border.offsetFrom,'text');
  assert.deepEqual(['top','bottom','left','right'].map(side=>border.edges[side].space),[9,7,10,12]);
  assert.equal(border.edges.top.sizeValue,12);assert.equal(border.display,'firstPage');
  assert.deepEqual(project(after).sections.slice(1),project(d.original).sections.slice(1));
  const actual=await edges(d);d.note('applied',{actual,border});assert.equal(actual[0].edges.length,8);
  await d.cold('layer',true);await borderPdf(c,d,key);
  await d.tab('layout');await d.button('页面边框');await d.observe(setting);
  await d.fill({bmode:'none'});await d.edit('clear',d.submit);
  const result=await edges(d);assert.equal(result[0],null);assert.ok(result[1]&&result[2]);await d.cold('clear');
  d.finish('T172','T173');
}
export const nlBordersFirst=c=>art(c,strict,'nl-borders-first');
export const nlBordersRest=c=>art(c,ordinary,'nl-borders-rest');


const markState=w=>({...project(w),headers:w.sections.map(s=>s.headers?.map(h=>[h.type,h.inherited,h.blocks.map(b=>b.text),h.watermarks]))});
const watermark='[data-word-watermark]';
const painted=d=>d.check((s,k)=>[...document.querySelectorAll(s)].map(p=>{
  const n=p.querySelector(k),img=n?.querySelector('img'),sty=n&&getComputedStyle(n),txt=n?.querySelector('.word-watermark-text');
  const hdr=p.querySelector('header.word-page-story');
  return {header:hdr?.textContent,images:hdr?.querySelectorAll('img').length,
    kind:n?.dataset.wordWatermark,opacity:sty?.opacity,text:n?.textContent,transform:n?.style.transform,
    color:txt?.style.color,layer:sty?.zIndex,pointer:sty?.pointerEvents,width:sty?.width,filter:img?.style.filter,loaded:img?.naturalWidth};
}),page,watermark);
export async function nlWatermark(c){
  const d=await scene(c,'nl-watermark',marks,markState);
  await d.setup('版式');await d.fill({firstPage:true});await d.edit('first',d.submit);
  for(const angle of [-28,0]){
    const title=angle?'DIAGONAL':'HORIZONTAL';
    if(angle)await d.section();await form(d,'文字水印',{'水印文字':title,'水印颜色':'#265083','不透明度（%）':34,'旋转角度（°）':angle},title);
    const {after}=await d.edit(title,()=>submitForm(d));
    const header=markState(after).headers[0],screen=await painted(d);d.note(title+'-stamp',{header,screen});
    assert.equal(header.length,2);assert.ok(header.every(h=>h[3]?.some(v=>v.text===title)));
    assert.ok(screen.length>=2&&screen.every(n=>n.text===title&&n.layer==='-1'&&n.pointer==='none'&&+n.opacity===.34&&
      n.color==='rgb(38, 80, 131)'&&n.transform.includes('rotate('+angle+'deg)')));
    await d.cold(title,true);
    const output=await preview(d,watermark,title);assert.ok(output.length===screen.length&&output.every(i=>i.text===title));
  }
  d.finish('T175');
}
async function attach(d,c){
  const picker='.path-picker[open]',address=picker+' .path-picker-toolbar input',folder=join(c.project,'files');
  const file=join(folder,'monalisa-500x500.png');
  await d.observe(address);
  await d.check((q,f)=>{const a=document.querySelector(q);a.value=f;a.form.requestSubmit()},address,folder);
  await d.click(picker+' .path-picker-row[data-path='+q(file)+']');await d.click(picker+' .path-picker-accept');
  return readFileSync(file);
}
export async function nlImageWatermark(c){
  const d=await scene(c,'nl-image-watermark',marks,markState);
  const parts=()=>unzipSync(readFileSync(join(c.project,marks)));
  const media=()=>Object.keys(parts()).filter(k=>k.startsWith('word/media/'));
  const base=media(),opening=markState(d.original);let data;
  for(const [tag,scale,washout] of [['cancel',100,true],['small',25,false],['washout',50,true]]){
    await d.section();await d.action('layout','图片水印','设置图片水印',tag+'-options');data=await attach(d,c);
    await d.observe(setting);await d.fill({watermarkScale:String(scale),washout,watermarkOpacity:46});
    await d.draft(tag+'-draft',['watermarkScale','washout','watermarkOpacity','watermarkScope']);
    if(tag==='cancel'){
      await d.cancel();assert.deepEqual(media(),base);assert.equal(await d.depth(),0);
      assert.deepEqual(markState(await d.word()),opening);d.note('cancelled',{media:media(),base});continue;
    }
    const {after}=await d.edit(tag,d.submit);assert.ok(after.sections[1].headers[0].inherited);
    await c.until(async()=>(await painted(d)).every(n=>n.loaded===500),'rendered local image');
    const found=await painted(d);d.note(tag+'-image',{found,headers:markState(after).headers});
    assert.ok(found.length>=2&&found.every(n=>n.kind==='picture'&&n.layer==='-1'&&n.pointer==='none'&&+n.opacity===.46));
    for(const n of found){assert.equal(n.filter.includes('contrast'),washout);close(parseFloat(n.width),500*scale/100)}
    await d.cold(tag,tag==='small');
    const zip=parts(),images=media();assert.equal(images.length,1);
    assert.ok(data.equals(Buffer.from(zip[images[0]])));
    d.note(tag+'-stored',{images,sha256:createHash('sha256').update(data).digest('hex')});
  }
  d.finish('T176');
}


export async function nlClearWatermark(c){
  const d=await scene(c,'nl-clear-watermark',marks,w=>({...markState(w),pictures:w.sections.map(s=>s.headers?.map(h=>h.blocks.map(b=>b.runs?.map(r=>Object.keys(r).sort()))))}));
  assert.ok(d.original.sections[1].headers[0].inherited);
  await d.section();await d.action('layout','页眉页脚','页眉','header-menu');await d.observe('[data-word-story-active]');
  await d.button('图片');await d.click(menu('本地图片…'));let photo;
  await d.edit('photo',async()=>{photo=await attach(d,c)});
  await d.button('返回正文');await d.idle();
  const base=await painted(d);d.note('plain-image',{base});
  assert.ok(base.every(i=>i.kind==='text'&&i.images>=1));
  for(const i of [1,0]){
    await d.section(i);await d.tab('layout');
    const {after}=await d.edit('remove-'+i,()=>d.button('移除本节水印'));
    const values=await painted(d);d.note('post-'+i,{values,headers:markState(after).headers});
    assert.ok(!after.sections[1].headers[0].inherited);
    assert.ok(values.every((n,j)=>n.images===base[j].images&&n.header===base[j].header));
    assert.deepEqual(values.map(v=>v.kind??''),[i===1?'text':'','']);
    await d.cold('removed-'+i,!!i);
    const archive=unzipSync(readFileSync(join(c.project,marks)));
    const media=Object.keys(archive).filter(path=>path.startsWith('word/media/')&&Buffer.from(archive[path]).equals(photo));
    assert.ok(media.length>0);const paper=await painted(d);assert.deepEqual(paper,values);
    d.note('header-media-'+i,{media,sha256:createHash('sha256').update(photo).digest('hex'),paper});
  }
  d.finish('T177');
}


export async function nlContents(c){
  const d=await scene(c,'nl-contents',toc),placement=6;
  const titles=w=>w.blocks.filter(b=>b.text==='目录');
  for(const [id,tab,menu,choice] of [['inline','reference','目录','2 级目录'],['simple','layout','目录页','简洁目录页'],['classic','layout','目录页','经典目录页']]){
    await d.choose(placement,2);const {after}=await d.edit(id,()=>d.action(tab,menu,choice,id+'-options'));
    const list=after.contentsTables;
    assert.equal(list.length,d.original.contentsTables.length+1);
    const table=list.at(-1),rows=after.blocks.filter(p=>table.paragraphIds.includes(p.id)&&p.text?.trim());
    const position=(await d.pieces(rows[0]))[0].n;
    const last=after.blocks.find(b=>b.text==='Check the tide board'),following=(await d.pieces(last))[0].n;
    const source=(await d.pieces(after.blocks[placement]))[0].n;
    const title=titles(after);d.note(id+'-index',{position,following,source,table,rows:rows.map(b=>b.text),heading:title[0]?.paragraphFormat});
    if(id==='inline'){
      assert.equal(title.length,0);assert.equal(position,source);
    }else{
      assert.equal(title.length,1);assert.equal(position,source+1);assert.ok(following>position);
      assert.equal((await d.pieces(title[0]))[0].n,position);assert.ok(title[0].paragraphFormat.pageBreakBefore);
      assert.equal(title[0].runs[0].fontSize,id==='classic'?22:18);
      assert.equal(title[0].paragraphFormat.alignment,id==='classic'?'center':'left');
      await d.check(s=>document.querySelector(s).scrollIntoView({block:'start'}),block(title[0]));await d.shot(id+'-page');
    }
    if(id!=='classic')await d.travel('撤销',0,d.original);
  }
  await d.cold('new-page',true);
  const w=await d.word(),i=w.blocks.findIndex(p=>p.text==='Check the tide board');
  await d.choose(i,0);await d.edit('rename',()=>d.typing('North '));
  await d.tab('reference');await d.button('更新目录');await d.observe(pop+' [aria-label="更新范围"]');
  await c.valueOf(pop+' [aria-label="目录"]',w.contentsTables.at(-1).id);
  await c.valueOf(pop+' [aria-label="更新范围"]','all');await d.shot('refresh');
  const {after}=await d.edit('update',()=>submitForm(d));
  const current=after.contentsTables.at(-1);
  const rows=after.blocks.filter(p=>current.paragraphIds.includes(p.id)&&p.text?.trim());
  assert.ok(rows.some(p=>p.text.startsWith('North Check the tide board')));
  assert.equal(titles(after).length,1);assert.ok(titles(after)[0].paragraphFormat.pageBreakBefore);
  assert.deepEqual(content(after).slice(0,6),content(d.original).slice(0,6));
  await d.cold('updated');d.finish('T184');
}
