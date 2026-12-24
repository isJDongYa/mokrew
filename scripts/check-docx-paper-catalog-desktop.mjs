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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
export const mixed=['docx-02-mixed-sections.docx'];
const q=JSON.stringify;
const setup='dialog.word-settings[open][aria-label="页面设置"]';
const menu=label=>'.overlay-layer [role^=menuitem][aria-label='+q(label)+']';
const cm=p=>Number((p*2.54/72).toFixed(2));
const near=(x,y,tol=1)=>assert.ok(Math.abs(x-y)<tol,x+' vs '+y);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sides=['top','bottom','left','right'];
const readMargins=layout=>sides.map(s=>cm(layout.margins[s]));
const bookSizes=[
  ['L008','A4',21,29.7],['L009','A3',29.7,42],['L010','8开',26,36.8],['L011','16开',18.4,26],
  ['L012','大16开',21,28.5],['L013','32开',13,18.4],['L014','大32开',14,20.3],
];

function measure(){
  return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(page=>{
    const box=page.getBoundingClientRect(),width=parseFloat(page.style.inlineSize),height=parseFloat(page.style.minBlockSize),scale=box.width/width;
    const span=e=>{
      const b=e.getBoundingClientRect();
      return {left:(b.left-box.left)/scale,right:(b.right-box.left)/scale,top:(b.top-box.top)/scale,bottom:(b.bottom-box.top)/scale};
    };
    const figures=[...page.querySelectorAll('table[data-word-table],[data-word-picture]')].map(n=>({kind:n.tagName,...span(n),
      rows:n.rows?.length,loaded:n.querySelector('img')?.naturalWidth}));
    const footer=page.querySelector('footer.word-page-story');
    const lines=[...page.querySelectorAll('p[data-paragraph]')].filter(p=>!p.closest('header,footer,td')&&p.innerText?.trim()).map(p=>{
      const range=document.createRange();range.selectNodeContents(p);
      return {id:p.dataset.paragraph,start:p.innerText.slice(0,12),...span(p),rows:new Set([...range.getClientRects()].map(r=>Math.round(r.top))).size};
    });
    const margins=['top','bottom','left','right'].map(k=>parseFloat(page.style.getPropertyValue('--page-'+k)));
    return {page:Number(page.dataset.documentPage),section:page.dataset.wordSection,width,height,scale,...span(page),margins,
      footer:footer&&{text:footer.innerText,...span(footer)},lines,figures};
  });
}
async function scenario(c,name,key){
  const d=await layoutRibbonScenario(c,key,name),read=(fn,...args)=>c.evaluate('('+fn+')('+args.map(x=>q(x)).join(',')+')');
  const layout=(w,index=0)=>w.sections[index].pageLayout;
  const shown=async(tag,idx=0)=>{
    await d.idle();
    const w=await d.word(),pages=await read(measure),current=layout(w,idx);
    d.note(tag+'-geometry',{pages,layout:current});
    assert.ok(pages.some(p=>p.section===w.sections[idx].id));
    for(const p of pages){
      const s=w.sections.find(s=>s.id===p.section).pageLayout;
      near(p.width,s.width*4/3);near(p.height,s.height*4/3);
      for(const [i,k]of sides.entries())near(p.margins[i],s.margins[k]*4/3);
      if(p.footer&&p.scale>0){
        assert.ok(p.footer.top>=0&&p.footer.bottom<=p.height+1,p.footer.text);
        const section=w.sections.find(s=>s.id===p.section);
        const first=section.differentFirstPage&&pages.find(g=>g.section===p.section)===p;
        const story=section.footers.find(f=>f.type===(first?'first':'default'));
        if(story?.blocks.some(b=>b.text.trim()))assert.ok(p.footer.text.trim());
        else assert.equal(p.footer.text.trim(),'');
      }
    }
    assert.deepEqual(w.blocks.map(p=>[p.text,p.styleId,p.paragraphFormat]),d.original.blocks.map(p=>[p.text,p.styleId,p.paragraphFormat]));
    return pages;
  };
  const draft=async(tag,keys)=>{
    await d.observe(setup);
    const values=await read((sel,keys)=>{
      const dialog=document.querySelector(sel);return Object.fromEntries(keys.map(k=>[k,dialog.querySelector('[name="'+k+'"]').value]));
    },setup,keys);
    d.note(tag+'-dialog',{values});await c.shot(key+'-'+tag+'-dialog');return values;
  };
  const start=async(idx=0)=>{
    await d.choose((await d.word()).sections[idx].startBlockIndex,2);
    await d.tab('layout');
  };
  const initialHash=sha(readFileSync(join(c.project,name)));
  const copy=async tag=>{
    if(tag==='L009'){
      const prior=await c.activeDocument(),expected=await d.word();
      await c.saveDocument();await c.reopenSavedOffice(name,'.document-body .office-page');await d.idle();
      const current=await d.word();assert.notEqual(await c.activeDocument(),prior);
      assert.deepEqual(current.sections,expected.sections);
      assert.deepEqual(current.blocks,expected.blocks);
      const source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',name);
      assert.equal(sha(readFileSync(source)),initialHash);
      d.note(tag+'-cold',{saved:sha(readFileSync(join(c.project,name))),sourceIntact:true});
      await c.shot(key+'-'+tag+'-cold');await d.click('button.document-mode[aria-label="编辑"]');await d.idle();
    }else await d.cold(tag,true);
    const bytes=readFileSync(join(c.project,name)),file=key+'-'+tag+'.docx';
    writeFileSync(join(c.savedChecklistSamples,file),bytes);d.note(tag+'-file',{file,hash:sha(bytes)});
  };
  const cancel=async()=>{
    await d.click(setup+' button[aria-label=取消]');await c.until(()=>c.evaluate('!document.querySelector('+q(setup)+')'),'cancel paper setup');
  };
  const print=async(tag,pages)=>{
    await d.tab('view');await clickWordRibbon(c,'button[aria-label=打印预览]:enabled');
    const paper='.word-print-preview[open] .word-print-sheets > .word-print-sheet > .word-print-paper';
    await d.observe(paper);await d.idle();
    const sheets=await read(sel=>[...document.querySelectorAll(sel)].map(n=>[parseFloat(n.style.inlineSize),parseFloat(n.style.blockSize)]),paper);
    d.note(tag+'-print',{sheets});assert.equal(sheets.length,pages.length);
    sheets.forEach(([w,h],i)=>{near(w,pages[i].width);near(h,pages[i].height)});
    await c.shot(key+'-'+tag+'-print');await d.press('Escape','Escape',27);
    await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close print');
  };
  return {...d,start,read,shown,draft,layout,copy,cancel,print};
}
async function catalog(c,items){
  const key='paper-'+items[0][0].toLowerCase(),d=await scenario(c,book[0],key);
  const open=async tag=>{
    await d.start();await d.button('纸张大小');await d.observe(menu('A4'));
    const entries=await c.evaluate('[...document.querySelectorAll(".overlay-layer [role=menuitemradio]")].map(n=>[n.ariaLabel,n.ariaChecked,n.querySelector("kbd")?.textContent])');
    d.note(tag+'-sizes',{entries});
    for(const [,label,w,h]of bookSizes)assert.equal(entries.find(x=>x[0]===label)[2],Math.round(w*10)+' × '+Math.round(h*10)+' mm');
    return entries;
  };
  let previous;
  for(const [id,label,width,height] of items){
    if(id==='L009'){
      await d.tab('view');await clickWordRibbon(c,'button[aria-label=多页]:enabled');await d.idle();
      const pair=await c.evaluate('[...document.querySelectorAll(".document-body .office-page[data-document-page]")].slice(0,2).map(p=>{const b=p.getBoundingClientRect();return [b.x,b.y,b.width]})');
      d.note(id+'-spread',{pair});assert.ok(pair[0][0]!==pair[1][0]);near(pair[0][1],pair[1][1],3);
    }
    await open(id+'-before');
    const {after}=await d.edit(id,()=>d.click(menu(label)));
    const l=d.layout(after);assert.deepEqual([cm(l.width),cm(l.height)],[width,height]);
    const pages=await d.shown(id);
    if(id==='L009'){
      assert.ok(pages[0].scale<1);
      const pair=pages.filter(p=>p.scale>0);assert.equal(pair.length,2);
      pair.forEach(p=>{near(p.width,29.7*96/2.54);near(p.height,42*96/2.54)});
    }
    await d.copy(id);const reopened=await d.shown(id+'-cold');
    assert.equal(reopened.length,pages.length);
    const sizes=await open(id+'-cold');assert.deepEqual(sizes.filter(a=>a[1]==='true').map(a=>a[0]),[label]);
    await d.click(menu('其他纸张大小'));const draft=await d.draft(id,['pageWidth','pageHeight','paperSize','orientation']);
    assert.deepEqual(draft,{pageWidth:String(width),pageHeight:String(height),paperSize:width+'/'+height,orientation:'portrait'});
    await d.cancel();
    if(['L008','L010'].includes(id))await d.print(id,reopened);
    if(['L011','L013'].includes(id)){
      const page=reopened.find(p=>p.figures.some(f=>id==='L011'?f.kind==='TABLE':!!f.loaded));
      assert.ok(page,'table or picture present');
      const selector=id==='L011'?'table[data-word-table]':'[data-word-picture]';
      await d.read(s=>document.querySelector('.document-body '+s).scrollIntoView({block:'center'}),selector);
      await d.idle();await c.shot(key+'-'+id+'-object');
      const edge=await d.read(sel=>{
        const n=document.querySelector('.document-body '+sel),p=n.closest('.office-page');
        const b=n.getBoundingClientRect(),box=p.getBoundingClientRect(),y=b.top+b.height/2;
        return {over:b.right-box.right,width:b.width,paper:box.width,
          outside:n.contains(document.elementFromPoint(box.right+8,y)),
          inside:n.contains(document.elementFromPoint(Math.min(box.right,b.right)-8,y))};
      },selector);
      d.note(id+'-edge',{edge});
      assert.equal(edge.outside,false);assert.equal(edge.inside,true);
      if(id==='L013'){
        assert.ok(edge.over>0);assert.ok(page.footer.text.includes(String(page.page)));
        await d.print(id,reopened);
      }
    }
    if(id==='L012')assert.ok(reopened.at(-1).footer?.text.trim());
    if(id==='L014')assert.notDeepEqual(reopened.flatMap(p=>p.lines.map(l=>[p.page,l.id,l.rows])),previous.flatMap(p=>p.lines.map(l=>[p.page,l.id,l.rows])));
    previous=reopened;
  }
  d.finish(...items.map(([id])=>id));
}
export const standard=c=>catalog(c,bookSizes.slice(0,3));
export const formats=c=>catalog(c,bookSizes.slice(3,5));
export const small=c=>catalog(c,bookSizes.slice(5));

export const floats=['docx-24-gantry-clearance-anchors.docx'];
const presets=[
  ['L001','普通',2.54,3.18],['L002','窄',1.27,1.27],['L003','适中',2.54,1.91],['L004','宽',2.54,5.08],
];
async function margins(c,items,name=book[0],override){
  const key=override??'margins-'+items[0][0].toLowerCase(),d=await scenario(c,name,key);
  const show=async()=>{
    await d.start();await d.button('页边距预设');await d.observe(menu('自定义页边距'));
  };
  for(const [id,label,tb,lr]of items){
    await show();
    const {after}=await d.edit(id,()=>d.click('.overlay-layer [role=menuitemradio][aria-label^="'+label+' "]'));
    const values=[tb,tb,lr,lr];assert.deepEqual(readMargins(d.layout(after)),values);
    const pages=await d.shown(id);assert.ok(pages.length>1);
    await show();await d.click(menu('自定义页边距'));
    const draft=await d.draft(id,sides);assert.deepEqual(sides.map(s=>Number(draft[s])),values);
    await d.cancel();
    if(name===book[0]){
      assert.ok(pages[1].lines.length>0);assert.ok(pages.at(-1).footer?.text.trim());
      if(id==='L004')assert.ok(pages.some(p=>p.figures.some(f=>f.kind==='TABLE')));
    }else{
      assert.equal(pages.flatMap(p=>p.figures.filter(f=>f.kind!=='TABLE')).length,5);
      const prior=summary=>summary.blocks.filter(b=>b.type==='image').map(b=>[b.drawingId,b.placement,b.anchor]);
      assert.deepEqual(prior(after),prior(d.original));
    }
    const selector=name===book[0]?'.document-body .office-page[data-document-page="2"]':'.document-body [data-word-picture="2"]';
    await d.read(s=>document.querySelector(s).scrollIntoView({block:'center'}),selector);
    await d.idle();await c.shot(key+'-'+id+'-second');
    await d.copy(id);const reopened=await d.shown(id+'-cold');assert.equal(reopened.length,pages.length);
    assert.deepEqual(reopened.map(p=>p.margins),pages.map(p=>p.margins));
  }
  d.finish(...items.map(([id])=>id));
}
export const normal=c=>margins(c,presets.slice(0,2));
export const wide=c=>margins(c,presets.slice(2));
export const floatMargins=c=>margins(c,presets.slice(3),floats[0],'margins-float');

export async function custom(c){
  const d=await scenario(c,book[0],'paper-custom');
  const open=async tag=>{
    await d.start();await d.action('layout','页边距预设','自定义页边距',tag);
    const values=await d.draft(tag,sides);
    assert.deepEqual(sides.map(k=>Number(values[k])),[1.98,1.73,2.16,2.16]);
    await d.fill('left',2.85);
  };
  await open('before');const before=await d.status();await d.cancel();
  assert.equal((await d.status()).cursor,before.cursor);assert.deepEqual(d.layout(await d.word()),d.layout(d.original));
  await open('again');const change=await d.edit('L005',d.submit);
  assert.deepEqual(readMargins(d.layout(change.after)),[1.98,1.73,2.85,2.16]);
  await d.shown('L005');await d.copy('L005');
  await d.start();await d.action('layout','纸张大小','其他纸张大小','custom');
  const keys=['pageWidth','pageHeight','orientation','paperSize','scope'];
  const draft=await d.draft('original',keys);assert.equal(draft.scope,'all');
  await d.fill('pageWidth',2);await d.fill('pageHeight',26);
  const old=await d.status();await d.click(setup+' button[type=submit]');
  const error=await d.read(sel=>document.querySelector(sel+' [role=alert]')?.textContent,setup);
  d.note('rejected',{error});assert.ok(error);
  assert.equal((await d.status()).revision,old.revision);assert.deepEqual(d.layout(await d.word()),d.layout(change.after));
  await d.fill('pageWidth',19.5);const ready=await d.draft('changed',keys);
  assert.equal(ready.paperSize,'custom');
  const {after}=await d.edit('L020',d.submit),p=d.layout(after);
  assert.deepEqual([cm(p.width),cm(p.height)],[19.5,26]);
  await d.copy('L020');await d.shown('L020-cold');
  await d.start();await d.action('layout','纸张大小','自定义','saved');
  const final=await d.draft('final',keys);assert.deepEqual(final,ready);
  await d.cancel();d.finish('L005','L020');
}

async function orientation(c,sectioned){
  const d=await scenario(c,sectioned?mixed[0]:book[0],sectioned?'orientation-sections':'orientation-book');
  const index=sectioned?1:0;
  for(const label of sectioned?['纵向','横向']:['横向','纵向']){
    const id=label==='纵向'?'L006':'L007';
    await d.start(index);const active=(await d.focused()).point;
    const {before,after,focus}=await d.edit(id,()=>d.action('layout','纸张方向',label,id));
    assert.equal(focus.point.id,active.id);assert.equal(focus.point.offset,active.offset);
    const a=d.layout(before,index),b=d.layout(after,index);
    assert.deepEqual(b,{...a,orientation:label==='纵向'?'portrait':'landscape',width:a.height,height:a.width});
    before.sections.forEach((s,i)=>{if(i!==index)assert.deepEqual(after.sections[i].pageLayout,s.pageLayout)});
    const pages=await d.shown(id,index);await d.copy(id);
    const cold=await d.shown(id+'-cold',index);
    assert.equal(cold.length,pages.length);
  }
  d.finish('L006','L007');
}
export const turns=c=>orientation(c,false);
export const sections=c=>orientation(c,true);
export const report=['docx-08-long-document-breaks.docx'];
async function columns(d,step,w,index=0){
  const {pageLayout:l,id}=w.sections[index],{columns}=l;
  const flow=await d.read(id=>[...document.querySelectorAll('.document-body .word-section-flow')].filter(n=>n.dataset.wordSection===id).map(b=>({
    page:Number(b.closest('[data-document-page]').dataset.documentPage),
    cols:[...b.querySelectorAll(':scope>.word-column')].map(c=>({
      width:parseFloat(c.style.inlineSize)*.75,gap:parseFloat(c.style.marginInlineEnd)*.75,
      rule:c.style.getPropertyValue('--word-column-rule'),texts:[...c.querySelectorAll(':scope>p[data-paragraph]')].map(p=>[p.dataset.paragraph,p.textContent]),
    })),
  })),id);
  d.note(step+'-columns',{columns,flow});
  if(columns.count===1){assert.equal(flow.length,0);return flow}
  assert.ok(flow.length);
  const room=l.width-l.margins.left-l.margins.right-(l.gutter??0);
  for(const {cols}of flow){
    assert.equal(cols.length,columns.count);
    near(cols.reduce((a,g)=>a+g.width+g.gap,0),room,.1);
    for(const [i,col] of cols.entries()){
      near(col.width,columns.items?.[i].width??(room-columns.spacing*(columns.count-1))/columns.count,.1);
      near(col.gap,i+1===cols.length?0:columns.items?.[i].spacing??columns.spacing,.1);
      assert.equal(!!col.rule,!!(columns.separator&&col.gap));
    }
  }
  return flow;
}
export async function two(c){
  const d=await scenario(c,book[0],'columns-two');
  await d.choose(4,2);assert.equal((await d.focused()).point.page,2);
  const {after}=await d.edit('double',()=>d.action('layout','分栏','两栏','two'));
  assert.equal(d.layout(after).columns.count,2);
  await columns(d,'double',after);await d.copy('double');await columns(d,'two-cold',await d.word());
  const room=d.layout(after).width-d.layout(after).margins.left-d.layout(after).margins.right;
  const prepare=async tag=>{
    await d.choose(4,2);await d.action('layout','分栏','更多分栏',tag);
    await d.fill('equal',false);await d.fill('separator',true);await d.fill('s0',16);await d.fill('w0',130);await d.fill('w1',room-146);await d.idle();
    const preview=await c.evaluate('[...document.querySelectorAll("dialog.word-settings[open] .word-page-sample > span")].map(n=>[n.getBoundingClientRect().width,n.style.borderInlineStart,n.style.flexGrow])');
    d.note(tag+'-preview',{preview});assert.equal(preview.length,2);near(+preview[0][2],130);near(+preview[1][2],room-146);
    assert.ok(preview[0][0]<preview[1][0]&&preview[1][1]);await c.shot('columns-'+tag+'-preview');
  };
  await prepare('cancel');const state=await d.status();await d.cancel();assert.equal((await d.status()).revision,state.revision);
  assert.deepEqual(d.layout(await d.word()),d.layout(after));
  await prepare('change');const custom=await d.edit('unequal',d.submit);
  assert.equal(d.layout(custom.after).columns.items[0].width,130);assert.ok(d.layout(custom.after).columns.separator);
  await columns(d,'unequal',custom.after);await d.copy('unequal');
  await d.choose(4,2);const single=await d.edit('single',()=>d.action('layout','分栏','一栏','single'));
  const one=d.layout(single.after).columns;
  assert.equal(one.count,1);assert.ok(!one.separator&&!one.items?.length);
  await columns(d,'single',single.after);assert.deepEqual(single.after.blocks,d.original.blocks);
  await d.copy('single');await columns(d,'single-cold',await d.word());
  d.finish('L021','L024');
}
export async function chosen(c){
  const d=await scenario(c,book[0],'columns-selected');
  const [left,right]=d.original.blocks.slice(4,6),sel=p=>'.document-body p[data-paragraph="'+p.id+'"]';
  await d.choose(4,2);await d.select(sel(left),sel(right),0,right.text.length);
  const {after}=await d.edit('selected',()=>d.action('layout','分栏','两栏','selection'));
  const parts=after.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout.columns.count,s.pageLayout.sectionStart]);
  d.note('boundaries',{parts});assert.deepEqual(parts.map(s=>s.slice(0,3)),[[0,4,1],[4,6,2],[6,d.original.blocks.length,1]]);
  assert.deepEqual(after.blocks.map(p=>p.text),d.original.blocks.map(p=>p.text));
  await columns(d,'two',after,1);await d.copy('selected');
  d.finish('L022');
}
export async function three(c){
  const d=await scenario(c,report[0],'columns-three');
  await d.choose(1,2);const {after}=await d.edit('three',()=>d.action('layout','分栏','三栏','three'));
  const clean=s=>s.replace(/[\s\u200b\u00ad]/gu,'');
  const expected=clean(d.original.blocks.map(p=>p.text).join(''));
  const check=async(tag,w)=>{
    assert.equal(d.layout(w).columns.count,3);
    const flow=await columns(d,tag,w);
    const got=clean(flow.flatMap(b=>b.cols.flatMap(g=>g.texts.map(t=>t[1]))).join(''));
    const at=flow.findIndex((b,i)=>i+1<flow.length&&b.cols[2].texts.length&&flow[i+1].cols[0].texts.length);
    assert.ok(at>=0,'at least two connected pages');
    const edge=[flow[at].cols[2].texts.at(-1),flow[at+1].cols[0].texts[0]];
    d.note(tag+'-boundary',{edge,expected:expected.length,got:got.length});
    assert.equal(got,expected);
  };
  await check('before',after);const left=await d.focused();await d.choose(1,2);
  const wide=await d.edit('a4',()=>d.action('layout','纸张大小','A4','paper'));
  assert.notEqual(d.layout(wide.after).width,d.layout(after).width);
  assert.equal(wide.focus.point.id,left.point.id);assert.equal(wide.focus.point.offset,left.point.offset);
  await check('after',wide.after);await d.copy('a4');await check('cold',await d.word());d.finish('L023');
}
