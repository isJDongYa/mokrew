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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {book,open,page,q,ribbon,sha,values} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {book};
const sizes={3:[125,176],5:[110,220],6:[120,230],7:[162,229],9:[229,324]};
const sides=['top','right','bottom','left'];
const twips=mm=>Math.round(mm*1440/25.4);
const cm=points=>Number((points*2.54/72).toFixed(2));
const near=(actual,expected,delta=.1)=>assert.ok(Math.abs(actual-expected)<delta,actual+' vs '+expected);
const item=name=>'.overlay-layer [role^=menuitem][aria-label='+q(name)+']';
const dialog='dialog.word-settings[open][aria-label="页面设置"]';
const name=number=>number+'号信封';
const layout=word=>word.sections[0].pageLayout;
const fonts=word=>word.blocks.map(block=>block.runs?.map(run=>[run.text,run.fontSize,run.styleId]));

function paper(){
  const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
  const dimensions=pages.map(p=>{
    const style=getComputedStyle(p);
    const width=parseFloat(p.style.inlineSize),height=parseFloat(p.style.minBlockSize);
    const margins=['Top','Right','Bottom','Left'].map(side=>parseFloat(style['padding'+side]));
    return {number:Number(p.dataset.documentPage),section:p.dataset.wordSection,width,height,margins,
      body:[width-margins[1]-margins[3],height-margins[0]-margins[2]]};
  });
  const title=pages[0].querySelector(':scope > p[data-paragraph]');
  const text=document.createTreeWalker(title,NodeFilter.SHOW_TEXT).nextNode();
  return {dimensions,title:title.textContent,fontSize:parseFloat(getComputedStyle(text.parentElement).fontSize)};
}

function setupState(){
  const dialog=document.querySelector('dialog.word-settings[open]');
  const field=key=>dialog.querySelector('[name="'+key+'"]');
  const sheet=dialog.querySelector('.word-page-sample');
  return {size:field('paperSize').selectedOptions[0].textContent,orientation:field('orientation').value,
    cm:['pageWidth','pageHeight','top','right','bottom','left'].map(key=>Number(field(key).value)),
    preview:['width','height','paddingTop','paddingRight','paddingBottom','paddingLeft'].map(key=>parseFloat(sheet.style[key])),
    error:dialog.querySelector('.word-settings-error')?.textContent};
}

async function envelopes(c,key) {
  const t=await open(c,book[0],key),{d,log}=t;
  const file=join(c.project,book[0]);
  const source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',book[0]);
  const read=fn=>c.evaluate('('+fn+')()');
  const initial=layout(t.word);
  assert.equal(t.word.sections.length,1);
  assert.ok(initial.width<initial.height);
  const margins=sides.map(s=>initial.margins[s]);
  const original={width:initial.width,height:initial.height,margins};
  const make=(number,landscape=false)=>{
    const [short,long]=sizes[number].map(mm=>twips(mm)/20);
    return {number,width:landscape?long:short,height:landscape?short:long,
      margins:number===5||number===6?[36,36,36,36]:margins};
  };
  const tab=async id=>{
    const selector=ribbon+' [data-office-tab='+q(id)+']';
    if(!await c.evaluate('Boolean(document.querySelector('+q(selector+'[aria-selected=true]')+'))'))await t.click(selector);
  };
  const button=async label=>{
    await tab('layout');
    await clickWordRibbon(c,'button.office-action[aria-label='+q(label)+']:enabled');
  };
  const menu=async label=>{
    const selector=item(label);
    await d.observe(selector);
    await c.evaluate('document.querySelector('+q(selector)+').scrollIntoView({block:"nearest",behavior:"instant"})');
    await t.click(selector);
  };
  const sizeMenu=async(stage,spec)=>{
    await button('纸张大小');
    await d.observe(item('其他纸张大小'));
    const entries=await read(()=>[...document.querySelectorAll('.overlay-layer [role=menuitemradio]')]
      .map(el=>({name:el.ariaLabel,checked:el.ariaChecked==='true',dimensions:el.querySelector('kbd')?.textContent})));
    log(stage,{entries});
    for(const [n,[a,b]] of Object.entries(sizes)){
      assert.equal(entries.find(row=>row.name===name(n))?.dimensions,
        spec.width>spec.height?b+' × '+a+' mm':a+' × '+b+' mm');
    }
    if(spec.number)assert.deepEqual(entries.filter(row=>row.checked).map(row=>row.name),[name(spec.number)]);
  };
  const setup=async(stage,spec)=>{
    await sizeMenu(stage+' menu',spec);
    await menu('其他纸张大小');
    await d.observe(dialog+' .word-page-sample');
    const state=await read(setupState);
    log(stage+' setup',state);
    const lengths=[spec.width,spec.height,...spec.margins];
    assert.equal(state.size,name(spec.number));
    assert.equal(state.orientation,spec.width>spec.height?'landscape':'portrait');
    assert.deepEqual(state.cm,lengths.map(cm));
    assert.ok(!state.error);
    const scale=state.preview[0]/spec.width;
    assert.ok(scale>0);
    lengths.forEach((v,i)=>near(state.preview[i],scale*v));
    await c.shot(stage+'-setup');
    const cursor=(await d.status()).cursor;
    await t.click(dialog+' button[aria-label=取消]');
    await c.until(()=>c.evaluate('!document.querySelector('+q(dialog)+')'),'close paper setup');
    assert.equal((await d.status()).cursor,cursor);
  };
  const baseline=await read(paper);
  assert.ok(baseline.fontSize>0);
  const check=async(stage,spec)=>{
    await t.idle();
    const word=await d.word(),l=layout(word);
    const state=await read(paper);
    log(stage,{layout:l,...state});
    assert.equal(word.sections.length,1);
    assert.deepEqual(values(word),values(t.word));
    assert.deepEqual(fonts(word),fonts(t.word));
    assert.deepEqual([l.width,l.height],[spec.width,spec.height]);
    assert.equal(l.orientation??'portrait',spec.width>spec.height?'landscape':'portrait');
    assert.deepEqual(sides.map(key=>l.margins[key]),spec.margins);
    assert.equal(state.title,baseline.title);
    assert.equal(state.fontSize,baseline.fontSize);
    assert.ok(state.dimensions.length>1);
    for(const [i,p] of state.dimensions.entries()){
      assert.equal(p.section,word.sections[0].id);
      assert.equal(p.number,i+1);
      near(p.width,spec.width*4/3,1);near(p.height,spec.height*4/3,1);
      near(p.width/p.height,spec.width/spec.height,.004);
      spec.margins.forEach((v,j)=>near(p.margins[j],v*4/3,1));
      assert.ok(p.body.every(n=>n>0));
    }
    if(spec.number===9){
      assert.ok(state.dimensions[0].width>baseline.dimensions[0].width);
      assert.ok(state.dimensions[0].height>baseline.dimensions[0].height);
    }
    return state;
  };
  const change=async(stage,before,after,run)=>{
    await t.edit(run);
    const state=await check(stage,after);
    await c.shot(stage+'-applied');
    await t.round(async phase=>{
      const spec=phase==='undo'?before:after;
      const current=await check(stage+' '+phase,spec);
      if(phase==='redo')assert.deepEqual(current,state);
      if(after.number===6 && phase==='undo')await setup(stage+'-back-to-five',spec);
    });
    return state;
  };
  const choose=async(stage,before,spec)=>{
    await sizeMenu(stage+' before',before);
    return change(stage,before,spec,()=>menu(name(spec.number)));
  };
  const preview=async(stage,spec,state)=>{
    await setup(stage,spec);
    await t.click('.office-file-menu');
    await t.click('[role=menuitem][aria-label="打印预览"]');
    const sheets='.word-print-preview[open] .word-print-sheets > .word-print-sheet > .word-print-paper';
    await d.observe(sheets);await t.idle();
    const pages=await c.evaluate('[...document.querySelectorAll('+q(sheets)+')].map(p=>[parseFloat(p.style.inlineSize),parseFloat(p.style.blockSize)])');
    log(stage+' print',{pages});
    assert.equal(pages.length,state.dimensions.length);
    for(const [width,height] of pages){
      near(width,spec.width*4/3,1);near(height,spec.height*4/3,1);
    }
    await c.shot(stage+'-preview');
    await d.press('Escape','Escape',27);
    await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close print preview');
  };
  const orient=async(stage,before,after)=>{
    await button('纸张方向');
    return change(stage,before,after,()=>menu(after.width>after.height?'横向':'纵向'));
  };
  let saved=t.report.initial;
  const persist=async(id,spec,expected)=>{
    const status=await d.status();
    assert.ok(status.dirty);
    assert.equal(sha(readFileSync(file)),saved);
    await t.test.reopen();await t.idle();
    const now=await d.status();
    assert.notEqual(now.id,status.id);assert.equal(now.dirty,false);
    assert.equal(sha(readFileSync(source)),t.report.source);
    const bytes=readFileSync(file),parts=unzipSync(bytes);
    assert.notEqual(sha(bytes),saved);saved=sha(bytes);
    const xml=strFromU8(parts['word/document.xml']);
    const size=xml.match(/<w:pgSz\b[^>]*>/gu),margins=xml.match(/<w:pgMar\b[^>]*>/gu);
    assert.equal(size.length,1);assert.equal(margins.length,1);
    const attr=(text,k)=>text.match(new RegExp(' w:'+k+'="([^"]+)"','u'))?.[1];
    assert.deepEqual(['w','h'].map(k=>Number(attr(size[0],k))),[spec.width,spec.height].map(v=>Math.round(v*20)));
    assert.equal(attr(size[0],'orient')??'portrait',spec.width>spec.height?'landscape':'portrait');
    assert.deepEqual(sides.map(k=>Number(attr(margins[0],k))),spec.margins.map(v=>Math.round(v*20)));
    const base=unzipSync(readFileSync(source));
    for(const k of Object.keys(base).filter(n=>/^word\/(styles\.xml|footer\d+\.xml|media\/.*)$/u.test(n)))assert.deepEqual(parts[k],base[k],k);
    log(id+' saved',{saved,size,margins,dirty:now.dirty});
    if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,id+'.docx'),bytes);
    await t.click('button.document-mode[aria-label=编辑]');
    await d.observe(page(1)+' p[data-word-paper-text]');
    assert.deepEqual(await check(id+' reopened',spec),expected);
    await c.shot(id+'-reopened');
    await setup(id+'-reopened',spec);
    d.record(id,null,{...t.report,saved});
  };
  await check(key+' original',original);
  return {t,original,make,choose,orient,preview,button,change,persist};
}

export async function three(c){
  const e=await envelopes(c,'envelope-three'),portrait=e.make(3),landscape=e.make(3,true);
  await e.choose('l015-size',e.original,portrait);
  const wide=await e.orient('l015-horizontal',portrait,landscape);
  await e.preview('l015-horizontal',landscape,wide);
  const tall=await e.orient('l015-vertical',landscape,portrait);
  await e.preview('l015-vertical',portrait,tall);
  await e.persist('l015',portrait,tall);
  c.passed('UI-L015');
}

export async function fiveSix(c){
  const e=await envelopes(c,'envelope-five-six'),five=e.make(5),six=e.make(6);
  const narrow={...e.original,margins:five.margins};
  // The margin preset acts on a section only when the body selection is collapsed.
  const first=e.t.word.blocks[0],line=e.t.d.line(first.id.split(':').at(-1));
  await e.t.d.clickGlyph(line,2);
  await e.t.d.select(line,line,2,2);
  const point=await e.t.d.cursor();
  assert.equal(point.id,first.id);assert.equal(point.offset,2);
  await e.button('页边距预设');
  await e.change('l016-narrow',e.original,narrow,()=>e.t.click('.overlay-layer [role=menuitemradio][aria-label^="窄 "]'));
  const state=await e.choose('l016',narrow,five);
  for(const p of [state.dimensions[0],state.dimensions.at(-1)]){
    const selector=page(p.number);
    await c.evaluate('document.querySelector('+q(selector)+').scrollIntoView({block:"center",behavior:"instant"})');
    await e.t.idle();
    const body=await c.evaluate('('+function(selector){
      const node=document.querySelector(selector),area=node.getBoundingClientRect();
      const footer=node.querySelector('footer.word-page-story');
      const box=footer.getBoundingClientRect(),scale=area.width/parseFloat(node.style.inlineSize);
      return {text:footer.textContent,left:(box.left-area.left)/scale,width:box.width/scale};
    }+')('+q(selector)+')');
    e.t.log('l016 body',{...p,footer:body});
    assert.ok(p.height>p.width);
    near(p.body[0],(five.width-72)*4/3,1);near(p.body[1],(five.height-72)*4/3,1);
    near(body.left,48,1);near(body.width,p.body[0],1);assert.ok(body.text.trim());
    await c.shot('l016-page-'+p.number);
  }
  await e.persist('l016',five,state);
  const next=await e.choose('l017',five,six);
  await e.persist('l017',six,next);
  c.passed('UI-L016','UI-L017');
}

async function size(c,id,number){
  const e=await envelopes(c,id),spec=e.make(number);
  const state=await e.choose(id,e.original,spec);
  await e.persist(id,spec,state);
  c.passed('UI-'+id.toUpperCase());
}
export const seven=c=>size(c,'l018',7);
export const nine=c=>size(c,'l019',9);
