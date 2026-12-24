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
import {open,area,action,active,field,floating,values,q,sha,tidal,sectionText} from './check-docx-story-paper-desktop.mjs';

export {tidal};
const caption=side=>side==='header'?'页眉':'页脚';
const state=async context=>context.evaluate('('+function(){
  const current=document.querySelector('[data-word-story-active]');
  const page=current?.closest('[data-document-page]');
  const control=name=>{
    const button=document.querySelector('.document-ribbon:not([hidden]) button[aria-label="'+name+'"]');
    return {disabled:button?.disabled,pressed:button?.getAttribute('aria-pressed')==='true',title:button?.title};
  };
  return {page:Number(page?.dataset.documentPage),section:page?.dataset.wordSection,
    side:current?.dataset.wordStory,variant:current?.dataset.wordStoryType,
    label:current?.querySelector('.word-story-editor-label')?.textContent,
    previous:control('前一节').disabled,next:control('后一节').disabled,
    header:control('页眉同前节'),footer:control('页脚同前节')};
}.toString()+')()');
const pages=async context=>context.evaluate('('+function(){
  return [...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(p=>{
    const info=side=>{
      const n=p.querySelector(':scope > '+side);
      return {type:n?.dataset.wordStoryType,text:n?.querySelector('p')?.textContent??'',
        fields:[...n?.querySelectorAll('[data-word-page-field]')??[]].map(a=>[a.dataset.wordPageField,a.textContent])};
    };
    return {page:Number(p.dataset.documentPage),section:p.dataset.wordSection,header:info('header'),footer:info('footer')};
  });
}.toString()+')()');
export async function navigation(context){
  const {d,word,log,enter,button}=await open(context,tidal[0],'story-navigation');
  const prior=await d.status();
  const initial=await pages(context);
  log('D108 baseline',{initial});
  assert.equal(word.sections.length,2);
  async function check(i,side,variant='first'){
    const which=word.sections[i].id;
    await d.observe('.office-page[data-word-section="'+which+'"] > '+side+active);
    const view=await state(context),caret=await d.cursor();
    log('section '+(i+1)+' '+side,{view,caret});
    assert.equal(view.side,side);assert.equal(view.section,which);
    assert.ok(view.label.includes('第 '+(i+1)+' 节'));
    assert.equal(view.previous,i===0);assert.equal(view.next,i===1);
    assert.equal(view.header.disabled,i===0);assert.equal(view.footer.disabled,i===0);
    assert.equal(caret.page,view.page);assert.ok(caret.id.includes('/'+side+'/'));
    assert.equal(initial[view.page-1].section,which);
    assert.equal(initial[view.page-1][side].type,view.variant);
    assert.equal(view.variant,variant);assert.equal(caret.visible,true);
  }
  await enter(1,'header');
  await check(0,'header');
  await button('后一节');await check(1,'header');
  await context.shot('story-navigation-header-2');
  await button('前一节');await check(0,'header');
  await button('转到页脚');await check(0,'footer');
  await button('后一节');await check(1,'footer');
  await context.shot('story-navigation-footer-2');
  await button('前一节');await check(0,'footer');
  await button('返回正文');
  // The second section starts on page 4. Its even and default pages
  // land in the opposite order to section 1, so a physical offset is wrong.
  for(const [side,variant,n] of [['header','even',6],['footer','default',5]]){
    await enter(n,side);
    await check(1,side,variant);
    await button('前一节');await check(0,side,variant);
    await context.shot('story-navigation-'+variant+'-1');
    await button('后一节');await check(1,side,variant);
    await button('返回正文');
  }
  assert.deepEqual(await pages(context),initial);
  const after=await d.status();
  assert.equal(after.revision,prior.revision);assert.equal(after.cursor,prior.cursor);assert.equal(after.dirty,false);
  log('no history entry',{cursor:after.cursor,dirty:after.dirty,revision:after.revision});
  context.passed('UI-T194');
}

// D108 supplies only headers. Retain its two sections, settings, title-page
// variants and links. For footer tests add distinct numbered/footer stories,
// including one independently owned by section 2, to its worktree copy.
const rels='word/_rels/document.xml.rels', types='[Content_Types].xml';
const variants=['first','even','default','first'];
const destination='https://example.org/tidal-gate#observations';
const withFooters=(xml,parts)=>{
  const seed=strFromU8(parts['word/header2.xml']);
  const references=[];
  for(const [i,variant] of variants.entries()){
    const path='footer'+(i+1)+'.xml',id='rFoot'+(i+1);
    const footer=seed.replaceAll('w:hdr','w:ftr').replace('Tidal intake · even readings · ','Tide '+(i+1)+' · ')
      .replace('</w:fldSimple>','</w:fldSimple><w:r><w:t>/</w:t></w:r>'
        +'<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>6</w:t></w:r></w:fldSimple>');
    parts['word/'+path]=strToU8(footer);
    parts['word/_rels/'+path+'.rels']=parts['word/_rels/header2.xml.rels'];
    parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>','<Override PartName="/word/'+path+'" '
      +'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'));
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>','<Relationship Id="'+id+'" '
      +'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="'+path+'"/></Relationships>'));
    references.push('<w:footerReference w:type="'+variant+'" r:id="'+id+'"/>');
  }
  let n=0;
  return xml.replaceAll('<w:type w:val="nextPage"/>',tag=>(n++===0?references.slice(0,3).join(''):references[3])+tag);
};
const getSlot=(w,i,side,type='even')=>w.sections[i][side+'s'].find(a=>a.type===type);
const fingerprint=w=>w.sections.flatMap((s,i)=>['header','footer'].flatMap(side=>
  s[side+'s'].map(a=>({i,side,type:a.type,inherited:!!a.inherited,path:a.partPath,
    text:sectionText(s,side,a.type),fields:a.blocks.flatMap(p=>p.runs.map(r=>r.field).filter(Boolean)),
    href:a.blocks.flatMap(p=>p.runs.map(r=>r.href).filter(Boolean))}))));
async function resume(context,d,click,side){
  const edit='button.document-mode[aria-label="编辑"]';
  if(await context.evaluate('Boolean(document.querySelector('+q(edit)+'))')) await click(edit);
  await d.observe(area(6,side));
  const selector=q(area(6,side)+' p');
  await context.evaluate('document.querySelector('+selector+').scrollIntoView({block:"center",behavior:"instant"})');
  await context.until(()=>context.evaluate('(()=>{const r=document.querySelector('+selector+').getBoundingClientRect();'
    +'const v=document.querySelector(".document-body").getBoundingClientRect();return r.top>=v.top&&r.bottom<=v.bottom})()'),'visible reopened story');
}
const menu=name=>'[role=menuitem][aria-label="'+name+'"]';
const linkRefs=(parts,target)=>{
  const xml=strFromU8(parts[target]);
  const rel=strFromU8(parts['word/_rels/'+target.slice(5)+'.rels']);
  assert.ok(xml.includes('<w:hyperlink r:id="rGate">'));
  assert.ok(rel.includes('Id="rGate"')&&rel.includes('Target="'+destination+'"'));
  return true;
};
const checkTarget=(parts,side,name)=>{
  const xml=strFromU8(parts['word/document.xml']);
  const sections=xml.match(/<w:sectPr\b[^>]*>.*?<\/w:sectPr>/gsu);
  assert.equal(sections.length,2);
  const id=sections[1].match(new RegExp('<w:'+side+'Reference[^>]*w:type="even"[^>]*r:id="([^"]+)"','u'))?.[1];
  if(!name)return assert.equal(id,undefined);
  assert.ok(id);
  const edges=strFromU8(parts[rels]).match(/<Relationship\b[^>]*\/>/gu);
  const edge=edges.find(row=>row.includes('Id="'+id+'"'));
  assert.ok(edge.includes('Target="'+name.slice(5)+'"'));
  linkRefs(parts,name);
};
export const unlinkHeader=context=>toggle(context,'header');
export const unlinkFooter=context=>toggle(context,'footer');
async function toggle(context,side){
  const key='story-link-'+side;
  const {d,word,log,enter,button,click,idle,edit,round,save,test}=await open(context,tidal[0],key,withFooters);
  const text=side==='header'?'本节标题':' 值班';
  const link=caption(side)+'同前节';
  const a=await pages(context),before=fingerprint(word);
  const slot=w=>getSlot(w,1,side);
  const first=getSlot(word,0,side);
  assert.equal(slot(word).inherited,true);
  assert.equal(slot(word).partPath,first.partPath);
  const here=row=>row.i===1&&row.side===side&&row.type==='even';
  const others=items=>items.filter(row=>!here(row));
  const original=before.find(here);
  // Inside the last literal before PAGE, avoiding the protected field itself.
  const at=side==='footer'?original.text.indexOf('1/6')-1:0;
  assert.ok(at>=0);
  const insert=value=>value.slice(0,at)+text+value.slice(at);
  assert.ok(original.href.includes(destination));
  assert.equal(a[5][side].type,'even');
  log('source',{before,pages:a});
  await enter(2,side);
  const firstState=await state(context);
  assert.equal(firstState[side].disabled,true);
  log('first section',{view:firstState});
  await button('返回正文');
  await enter(6,side);
  await d.observe(action(link)+'[aria-pressed="true"]');
  const name=side==='footer'?'UI-T196':'UI-T195';
  let path;
  const inspect=async(label,step)=>{
    const w=await d.word(),changes=fingerprint(w),part=changes.find(here);
    const paper=await pages(context);
    const own=step===1||step===2,typed=step===2;
    const view=await state(context);
    log(label,{step,part,paper:paper[5],view});
    if(!label.endsWith('reopened')){
      assert.equal(view.page,6);assert.equal(view.side,side);
      assert.equal(view[side].pressed,!own);
      assert.equal(view[side==='header'?'footer':'header'].pressed,true);
      assert.equal(view.label.includes('与上一节相同'),!own);
    }
    assert.deepEqual(values(w),values(word));
    assert.deepEqual(others(changes),others(before));
    if(own){
      assert.notEqual(part.path,original.path);
      path??=part.path;
      assert.equal(part.path,path);
    }
    assert.deepEqual(part,{...original,inherited:!own,path:own?path:original.path,text:typed?insert(original.text):original.text});
    const expected=structuredClone(a);
    if(typed)expected[5][side].text=insert(expected[5][side].text);
    assert.deepEqual(paper,expected);
  };
  await edit(()=>button(link));
  await inspect('unlinked',1);await round(inspect);
  await context.shot(key+'-independent');
  await d.clickGlyph(area(6,side)+active+' p',at);
  const cursor=await d.cursor();
  log('paper insertion',{cursor});
  assert.equal(cursor.offset,at);assert.equal(cursor.page,6);
  await edit(()=>d.typing(text));
  await inspect('typed',2);await round(inspect,2);
  await context.shot(key+'-edited');
  const {a:prior,b:detached}=await save();
  await resume(context,d,click,side);await inspect('independent reopened',2);
  checkTarget(detached,side,path);
  assert.ok(strFromU8(detached[path]).includes(text));
  for(const item of before)assert.deepEqual(detached[item.path],prior[item.path]);
  await enter(6,side);
  const warning='用上一节替换本节'+caption(side);
  const retained=await d.status();
  await button(link);await d.observe(menu(warning));await d.observe(menu('取消'));
  await context.shot(key+'-confirm');
  await click(menu('取消'));await inspect('cancel relink',2);
  assert.equal((await d.status()).revision,retained.revision);
  await button(link);await edit(()=>click(menu(warning)));
  await inspect('confirmed relink',3);await round(inspect,3);
  const old=await d.status();
  await test.reopen();await idle();
  const fresh=await d.status();
  assert.notEqual(fresh.id,old.id);assert.equal(fresh.dirty,false);
  await resume(context,d,click,side);await inspect('relinked reopened',3);
  const finalBytes=readFileSync(join(context.project,tidal[0]));
  const final=unzipSync(finalBytes);
  checkTarget(final,side,undefined);
  for(const item of before)assert.deepEqual(final[item.path],prior[item.path]);
  assert.ok(!final[path]&&!final['word/_rels/'+path.slice(5)+'.rels']);
  assert.ok(!strFromU8(final[rels]).includes('Target="'+path.slice(5)+'"'));
  assert.ok(!strFromU8(final[types]).includes('PartName="/'+path+'"'));
  log('section references',{path,source:original.path,detachedReference:true,relinkedReference:false,
    reconnected:sha(finalBytes),
    oldPartStayedInPackage:!!final[path],dirty:fresh.dirty,warning});
  await context.shot(key+'-reopened');
  context.passed(name);
}
export const deleteHere=context=>remove(context,'here');
export const deleteSection=context=>remove(context,'section');
export const deleteAll=context=>remove(context,'all');
async function remove(context,scope){
  const all=scope==='all',section=scope==='section';
  const key='story-delete-'+scope;
  const {d,word,log,enter,click,edit,round,save}=await open(context,tidal[0],key,withFooters);
  const initial=fingerprint(word),paper=await pages(context);
  const target=(i,side,type)=>all||(i===1&&(section||side==='footer'&&type==='even'));
  assert.equal(initial.filter(a=>a.fields.includes('PAGE')).length,12);
  assert.equal(initial.filter(a=>a.fields.includes('NUMPAGES')).length,6);
  for(const p of paper)for(const side of ['header','footer'])
    assert.deepEqual(p[side].fields.filter(([name])=>name==='PAGE'),[['PAGE',String(p.page)]]);
  log('D108 with footers',{initial,paper});
  await enter(6,'footer',field(6));await click(floating('删除页码'));
  const here=menu('仅删除本节此类页脚中的页码 · 偶数页'),global=menu('删除全文页码');
  const whole=menu('删除本节全部页码');
  await d.observe(here);await d.observe(whole);await d.observe(global);
  const order=await context.evaluate("Array.from(document.querySelectorAll('[role=menuitem]'),b=>b.getAttribute('aria-label')).filter(n=>n?.includes('删除')&&n.includes('页码'))");
  assert.deepEqual(order,['仅删除本节此类页脚中的页码 · 偶数页','删除本节全部页码','删除全文页码']);
  await context.shot(key+'-scope');
  const paths={};
  const inspect=async(stage,n)=>{
    const current=await d.word(),now=fingerprint(current),view=await pages(context);
    log(stage,{n,now,view});
    assert.deepEqual(values(current),values(word));
    const changed=structuredClone(initial),physical=structuredClone(paper);
    if(n){
      for(const row of changed){
        if(!target(row.i,row.side,row.type))continue;
        row.fields=row.fields.filter(a=>a!=='PAGE');
        row.text=row.text.replace(' · 1',' · ');
        if(!all&&row.inherited){
          const currentPath=getSlot(current,1,row.side,row.type).partPath;
          assert.notEqual(currentPath,row.path);
          const key=row.side+'/'+row.type;
          paths[key]??=currentPath;row.path=paths[key];row.inherited=false;
        }
      }
      for(const p of physical)for(const side of ['header','footer']){
        if(!target(word.sections.findIndex(s=>s.id===p.section),side,p[side].type))continue;
        p[side].fields=p[side].fields.filter(([name])=>name!=='PAGE');
        p[side].text=p[side].text.replace(' · '+p.page,' · ');
      }
    }
    assert.deepEqual(now,changed);
    assert.deepEqual(view,physical);
  };
  await edit(()=>click(all?global:section?whole:here));
  await inspect('delete',1);await round(inspect);
  await context.shot(key+'-removed');
  const {a,b}=await save();await resume(context,d,click,'footer');await inspect('cold',1);
  if(all){
    for(const k of [rels,types,...Object.keys(a).filter(k=>/word\/_rels\/(header|footer).+rels$/u.test(k))])
      assert.deepEqual(b[k],a[k]);
    for(const part of new Set(initial.map(a=>a.path))){
      assert.doesNotMatch(strFromU8(b[part]),/\bPAGE\b/u);
      if(part.includes('footer'))assert.match(strFromU8(b[part]),/\bNUMPAGES\b/u);
      if(strFromU8(a[part]).includes('rGate'))linkRefs(b,part);
    }
  }else if(section){
    assert.equal(new Set(Object.values(paths)).size,5);
    for(const side of ['header','footer'])checkTarget(b,side,paths[side+'/even']);
    for(const row of fingerprint(await d.word())){
      if(row.i===0)assert.deepEqual(b[row.path],a[row.path]);
      else{
        assert.doesNotMatch(strFromU8(b[row.path]),/\bPAGE\b/u);
        if(row.side==='footer')assert.match(strFromU8(b[row.path]),/\bNUMPAGES\b/u);
        if(row.href.length)linkRefs(b,row.path);
      }
    }
  }else{
    const path=paths['footer/even'];
    checkTarget(b,'footer',path);
    assert.doesNotMatch(strFromU8(b[path]),/\bPAGE\b/u);
    assert.match(strFromU8(b[path]),/\bNUMPAGES\b/u);
    for(const item of initial)assert.deepEqual(b[item.path],a[item.path]);
  }
  log('verified package',{scope,paths,order,
    remaining:fingerprint(await d.word()).filter(a=>a.fields.includes('PAGE')).length,
    totalFields:fingerprint(await d.word()).filter(a=>a.fields.includes('NUMPAGES')).length});
  await context.shot(key+'-reopened');
  context.passed('UI-T204-'+scope);
}
