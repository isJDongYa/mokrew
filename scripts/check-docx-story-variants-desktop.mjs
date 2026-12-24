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
import {strFromU8,strToU8,unzipSync} from 'fflate';
import {open,area,active,measure,q,sectionText,sha,tidal,values} from './check-docx-story-paper-desktop.mjs';

export {tidal};
const sides=['header','footer'];
const types=['first','default','even'];
const caption={header:'页眉',footer:'页脚'};
const rels='word/_rels/document.xml.rels',mime='[Content_Types].xml';
const menu=name=>'[role=menuitem][aria-label="'+name+'"]';
const slot=(section,side,type)=>section[side+'s'].find(block=>block.type===type);
const variant=(page,state)=>page===1||(page===4&&state.first)?'first':page%2===0&&state.even?'even':'default';

// D108 has six pages with three header variants, inherited by section 2.
// Add equivalent PAGE footers to section 1 only, on the throwaway copy.
function addFooters(xml,parts){
  const seed=strFromU8(parts['word/header1.xml']);
  const refs=types.map((type,i)=>{
    const path='footer'+(i+1)+'.xml',id='rFoot'+(i+1);
    parts['word/'+path]=strToU8(seed.replaceAll('w:hdr','w:ftr').replace('Tidal intake · first briefing','West · '+type));
    parts[mime]=strToU8(strFromU8(parts[mime]).replace('</Types>','<Override PartName="/word/'+path+'" '
      +'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'));
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>','<Relationship Id="'+id+'" '
      +'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="'+path+'"/></Relationships>'));
    return '<w:footerReference w:type="'+type+'" r:id="'+id+'"/>';
  });
  return xml.replace('<w:type w:val="nextPage"/>',refs.join('')+'$&');
}

const view=context=>context.evaluate('('+function(){
  const current=document.querySelector('[data-word-story-active]');
  const pressed=name=>document.querySelector('.document-ribbon:not([hidden]) button[aria-label="'+name+'"]')?.getAttribute('aria-pressed');
  return {page:Number(current?.closest('[data-document-page]')?.dataset.documentPage),
    type:current?.dataset.wordStoryType,side:current?.dataset.wordStory,
    label:current?.querySelector('.word-story-editor-label')?.textContent,
    first:pressed('首页不同'),even:pressed('奇偶页不同'),header:pressed('页眉同前节'),footer:pressed('页脚同前节')};
}.toString()+')()');

export async function run(context){
  const {d,word,log,button,enter,click,idle,edit,round,save,test,report}=await open(context,tidal[0],'story-tidal-variants',addFooters);
  const source=word.sections[0];
  const state={first:true,even:true,owned:{}};
  let focus;
  const verify=async(stage,expected=state)=>{
    await idle();
    const w=await d.word(),controls=focus?await view(context):null;
    const pages=(await measure(context)).map(({section,variant,header,footer,number})=>({section,variant,header,footer,number}));
    const second=w.sections[1];
    const parts=Object.fromEntries(sides.flatMap(side=>types.map(type=>{
      const story=slot(second,side,type);
      return [side+'/'+type,{path:story?.partPath,linked:!!story?.inherited,text:sectionText(second,side,type)}];
    })));
    log(stage,{first:!!second.differentFirstPage,even:!!w.evenAndOddHeaders,controls,pages,parts});
    assert.deepEqual(values(w),values(word));
    assert.equal(w.sections.length,2);
    assert.ok(w.sections[0].differentFirstPage);
    assert.equal(!!second.differentFirstPage,expected.first);
    assert.equal(!!w.evenAndOddHeaders,expected.even);
    const paths=new Set();
    for(const side of sides)for(const type of types){
      const key=side+'/'+type,original=slot(source,side,type),text=sectionText(source,side,type);
      const owned=Object.hasOwn(expected.owned,key);
      assert.equal(sectionText(w.sections[0],side,type),text);
      assert.equal(slot(w.sections[0],side,type).partPath,original.partPath);
      paths.add(original.partPath);
      assert.equal(parts[key].linked,!owned,key);
      assert.equal(parts[key].path===original.partPath,!owned,key);
      assert.equal(parts[key].text,(expected.owned[key]??'')+text,key);
      paths.add(parts[key].path);
      const markup=story=>story.blocks.flatMap(p=>p.runs.filter(r=>r.field||r.href).map(r=>[r.field,r.href]));
      assert.deepEqual(markup(slot(second,side,type)),markup(original));
    }
    assert.equal(paths.size,6+Object.keys(expected.owned).length);
    assert.equal(pages.length,6);
    for(const [index,paper] of pages.entries()){
      const page=index+1,type=variant(page,expected);
      assert.equal(paper.section,w.sections[Number(page>3)].id);
      assert.equal(paper.variant,type);
      assert.equal(paper.number,String(page));
      for(const side of sides){
        const prefix=page>3?expected.owned[side+'/'+type]??'':'';
        assert.equal(paper[side],prefix+sectionText(source,side,type).replace(/\b1\b/u,String(page)),page+' '+side);
      }
    }
    if(focus){
      const type=variant(focus.page,expected);
      assert.equal(controls.page,focus.page);
      assert.equal(controls.type,type);
      assert.equal(controls.side,focus.side);
      for(const flag of ['first','even'])assert.equal(controls[flag],String(expected[flag]),flag);
      for(const side of sides)assert.equal(controls[side],String(parts[side+'/'+type].linked),side);
      assert.equal(controls.label.includes('与上一节相同'),parts[focus.side+'/'+type].linked);
    }
    return w;
  };
  const change=async(label,update,run)=>{
    const prior=structuredClone(state);
    await edit(run);
    update();
    await verify(label);
    await round((step,n)=>verify(step+' '+label,n?state:prior));
  };
  const toggle=key=>{
    const label=key==='first'?'首页不同':'奇偶页不同';
    return change(label,()=>{state[key]=!state[key]},()=>button(label));
  };
  const visit=async(page,side)=>{
    if(focus?.page===page&&focus.side!==side)await button('转到'+caption[side]);
    else if(focus?.page!==page){
      if(focus)await button('返回正文');
      await enter(page,side);
    }
    focus={page,side};
    await verify('visit '+page+' '+side);
  };
  await verify('D108 with numbered footers');
  await visit(4,'header');
  await toggle('first');
  await toggle('even');
  await visit(4,'footer');
  await toggle('first');
  await toggle('even');
  for(const [i,type] of types.entries())for(const side of sides){
    const page=i+4,key=side+'/'+type;
    const prefix=(side==='header'?'东':'尾')+['首','奇','偶'][i];
    await visit(page,side);
    await change('unlink '+key,()=>{state.owned[key]=''},()=>button(caption[side]+'同前节'));
    await d.clickGlyph(area(page,side)+active+' p',0);
    const cursor=await d.cursor();
    log('insert '+key,{cursor});
    assert.equal(cursor.offset,0);
    assert.equal(cursor.page,page);
    await change('type '+key,()=>{state.owned[key]=prefix},()=>d.typing(prefix));
  }
  await context.shot('tidal-all-detached');
  const {a:before}=await save();
  const detached=new Map();
  const cold=async(label,first=false)=>{
    if(!first){
      const status=await d.status();
      assert.ok(status.dirty);
      await test.reopen();await idle();
      const now=await d.status();
      assert.notEqual(now.id,status.id);
      assert.equal(now.dirty,false);
    }
    focus=null;
    const editMode='button.document-mode[aria-label="编辑"]';
    if(await context.evaluate('Boolean(document.querySelector('+q(editMode)+'))'))await click(editMode);
    await d.observe(area(6,'header'));
    const w=await verify('reopened '+label);
    const bytes=readFileSync(join(context.project,tidal[0]));
    const after=unzipSync(bytes);
    const main=strFromU8(after['word/document.xml']);
    const sections=/<w:sectPr\b[^>]*>.*?<\/w:sectPr>/gsu;
    const body=parts=>strFromU8(parts['word/document.xml']).match(/<w:body>.*<\/w:body>/su)[0].replace(sections,'');
    assert.equal(body(after),body(before));
    const sec=main.match(sections);
    assert.equal(sec.length,2);
    const flag=tag=>!!tag&&!/w:val="(?:0|false|off)"/u.test(tag);
    assert.ok(flag(sec[0].match(/<w:titlePg\b[^>]*>/u)?.[0]));
    assert.equal(flag(sec[1].match(/<w:titlePg\b[^>]*>/u)?.[0]),state.first);
    const settings=strFromU8(after['word/settings.xml']);
    assert.equal(flag(settings.match(/<w:evenAndOddHeaders\b[^>]*>/u)?.[0]),state.even);
    const refs=sec[1].match(/<w:(?:header|footer)Reference\b[^>]*\/>/gu)??[];
    const edges=strFromU8(after[rels]).match(/<Relationship\b[^>]*\/>/gu);
    assert.equal(refs.length,Object.keys(state.owned).length);
    for(const side of sides)for(const type of types){
      const key=side+'/'+type,origin=slot(source,side,type).partPath;
      assert.deepEqual(after[origin],before[origin]);
      const ref=refs.find(s=>s.startsWith('<w:'+side+'Reference')&&s.includes('w:type="'+type+'"'));
      if(!Object.hasOwn(state.owned,key)){
        assert.ok(!ref);
        const old=detached.get(key);
        assert.ok(!after[old]&&!after['word/_rels/'+old.slice(5)+'.rels']);
        assert.ok(!edges.some(s=>s.includes('Target="'+old.slice(5)+'"')));
        assert.ok(!strFromU8(after[mime]).includes('PartName="/'+old+'"'));
        continue;
      }
      const path=slot(w.sections[1],side,type).partPath;
      if(first)detached.set(key,path);
      assert.equal(path,detached.get(key));
      const id=ref.match(/r:id="([^"]+)"/u)[1];
      assert.ok(edges.some(s=>s.includes('Id="'+id+'"')&&s.includes('Target="'+path.slice(5)+'"')));
      const text=strFromU8(after[path]);
      assert.ok(text.includes(state.owned[key]));
      assert.match(text,/w:instr="\s*PAGE\s*"/u);
      if(key==='header/even'){
        assert.ok(text.includes('<w:hyperlink r:id="rGate">'));
        assert.deepEqual(after['word/_rels/'+path.slice(5)+'.rels'],before['word/_rels/header2.xml.rels']);
      }
    }
    log('package '+label,{sha:sha(bytes),body:sha(body(after)),refs,first:state.first,even:state.even,
      sourcePartsUnchanged:true,dirty:(await d.status()).dirty});
  };
  await cold('all independent',true);
  for(const [page,side] of [[4,'header'],[5,'footer'],[6,'header']]){
    const key=side+'/'+variant(page,state);
    await visit(page,side);
    const link=caption[side]+'同前节',warning='用上一节替换本节'+caption[side];
    const previous=await d.status();
    await button(link);
    await d.observe(menu(warning));
    if(page===4)await context.shot('tidal-confirm-first');
    await click(menu('取消'));
    await verify('cancel '+key);
    assert.equal((await d.status()).revision,previous.revision);
    await button(link);
    await change('relink '+key,()=>{delete state.owned[key]},()=>click(menu(warning)));
  }
  await visit(4,'footer');
  await toggle('first');
  await toggle('even');
  await context.shot('tidal-default-only');
  await cold('hidden first and even');
  await visit(4,'header');
  await toggle('even');
  await toggle('first');
  await cold('mixed links');
  for(const page of [4,5,6]){
    await visit(page,'header');
    await visit(page,'footer');
    await context.shot('tidal-mixed-'+page);
  }
  assert.equal(sha(readFileSync(join(context.mediaFixture,'__echoink_document_fixtures__','docx',tidal[0]))),report.source);
  context.passed('UI-T199');
}
