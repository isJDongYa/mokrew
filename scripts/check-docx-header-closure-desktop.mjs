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
// LY-10 / FL-16 / FL-17 and UI-T124. Only edit isolated file-tree copies.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8,strToU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe,embeddedPicture} from './check-docx-page-geometry-desktop.mjs';

const handbook='docx-01-operations-handbook.docx',tidal='docx-69-tidal-intake-headers.docx';
export const entryFixtures=[handbook,tidal];
const ribbon='.document-ribbon:not([hidden])';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const button=label=>ribbon+' button[aria-label="'+label+'"]';
const page=i=>'.document-body .office-page[data-document-page="'+i+'"]';
const region=(i,story)=>page(i)+' > '+story+'.word-page-story';
const active='[data-word-story-active]';
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const idle=evaluate=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');

export async function checkHeaderEntry(context){
  const {resize,mouseClick,evaluate,shot,until,passed,project,host,activeDocument}=context;
  const d=localDocxDriver(context),results=[];
  await resize(1760,980);
  const click=async sel=>{await d.observe(sel);await mouseClick(sel);await idle(evaluate)};
  for(const [name,body,number,type] of [[handbook,'E0000001',1,'default'],[tidal,'E0000005',6,'even']]){
    if(results.length)await context.toggleMax(false);
    await d.scenario(name);
    const id=await activeDocument(),path=join(project,name),original=readFileSync(path);
    const native=host.runtime.tree.startById('mokrew.document.docx').get(id).native;
    const baseline=await d.status(),ast=native.ast();
    const parts=ast.container.parts.map(p=>p.path);
    const sample=name===handbook?'D008':'D108';
    for(const channel of ['menu','button'])for(const story of ['header','footer']){
      const label=story==='header'?'页眉':'页脚';
      const exists=name===handbook?story==='footer':story==='header';
      assert.equal(parts.some(path=>path.startsWith('word/'+story)),exists);
      await d.clickGlyph(d.line(body),3);
      await click(tab('insert'));
      if(channel==='menu'){
        await click(button('页眉页脚'));
        await click('[role=menuitem][aria-label="'+label+'"]');
      }else await click(button(label));
      const selector=region(number,story)+active;
      await until(()=>evaluate('!!document.querySelector('+JSON.stringify(selector+',dialog[data-word-story][open]')+')'),
        sample+' '+label+' enters on the selected page');
      // The pointer can otherwise rest over a new ribbon action whose
      // tooltip consumes Escape. Move onto the paper without clicking it.
      await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',x:850,y:470});
      await idle(evaluate);
      const result=await evaluate(`(()=>{
        const sel=getSelection(),active=document.querySelector('${active}'),modal=document.querySelector('dialog[data-word-story][open]');
        const p=active?.querySelector('p');
        return {element:[document.activeElement.className,document.activeElement.getAttribute("aria-label")],dialog:modal?.getAttribute('aria-label'),story:active?.dataset.wordStory,
          variant:active?.dataset.wordStoryType,page:active?.closest('.office-page')?.dataset.documentPage,
          focused:!!p&&p.contains(sel.focusNode)&&sel.isCollapsed,
          text:p?.textContent??'',selectedTab:document.querySelector('${tab('story')}')?.ariaSelected};
      })()`);
      results.push({sample,channel,story,exists,...result});
      d.record('entry',null,results);
      await shot('entry-'+sample+'-'+channel+'-'+story);
      assert.equal(result.dialog,undefined,JSON.stringify(result));
      assert.equal(result.story,story);assert.match(result.element[0],/document-body/u);
      assert.equal(result.selectedTab,'true');
      assert.equal(result.variant,type);assert.equal(result.page,String(number));
      assert.ok(result.focused,JSON.stringify(result));
      if(exists)assert.match(result.text,name===handbook?/Echo Ink QA/u:/Tidal intake .*even readings/u);
      else assert.equal(result.text.replace(/[\u200B\uFEFF]/gu,'').trim(),'');
      await d.press('Escape','Escape',27);
      await until(()=>evaluate('!document.querySelector("'+active+'")'),'cancel story on Escape');
      await d.observe(tab('insert')+'[aria-selected=true]');
      const after=await d.status();
      for(const key of ['revision','dirty','cursor'])assert.equal(after[key],baseline[key]);
      assert.strictEqual(native.ast(),ast);
      assert.deepEqual(native.ast().container.parts.map(p=>p.path),parts);
      assert.equal(digest(native.serialize()),digest(original));
      assert.equal(digest(readFileSync(path)),digest(original));
      Object.assign(results.at(-1),{revision:after.revision,cursor:after.cursor,dirty:after.dirty,sha:digest(original)});
      d.record('entry',null,results);
    }
  }
  passed('UI-T124');
}

export const sharedHeaderFixtures=[tidal];
const main='word/document.xml',rels='word/_rels/document.xml.rels',types='[Content_Types].xml';
const sections=xml=>xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu);
const relationBase='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const wBase='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const override=(part,role)=>'<Override PartName="/'+part+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+role+'+xml"/>';
function register(parts,part,role,id,xml){
  assert.ok(!parts[part]);
  parts[part]=strToU8(xml);
  parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>',override(part,role)+'</Types>'));
  if(id)parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
    '<Relationship Id="'+id+'" Type="'+relationBase+'/'+role+'" Target="'+part.slice(5)+'"/></Relationships>'));
}
const bodyFor=(xml,layouts)=>{
  // Three physical pages per section, keeping all three page-story variants visible.
  const body=layouts.map((sect,i)=>[0,1,2].map(j=>
    '<w:p><w:pPr>'+(j?'<w:pageBreakBefore/>':'')+(j===2&&i<layouts.length-1?sect:'')+
    '</w:pPr><w:r><w:t>Station '+(i+1)+' reading '+(j+1)+'</w:t></w:r></w:p>').join('')).join('');
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+layouts.at(-1)+'</w:body>');
};
const slot=number=>number%3===1?'first':number%2===0?'even':'default';
const sources={first:'word/header1.xml',even:'word/header2.xml',default:'word/header3.xml'};
const textBySlot={first:'first briefing',even:'even readings',default:'odd watch'};
const diff=(a,b)=>[...new Set([...Object.keys(a),...Object.keys(b)])]
  .filter(k=>!a[k]||!b[k]||digest(a[k])!==digest(b[k])).sort();
const sideText=(side,text)=>'<w:'+side+' xmlns:w="'+wBase+'"><w:p>'+(text?'<w:r><w:t>'+text+'</w:t></w:r>':'')+'</w:p></w:'+side+'>';

export async function checkThreeSections(context){
  const {evaluate,until,mouseClick,shot,project,passed}=context;
  const test=probe(context,tidal),d=localDocxDriver(context);
  test.prepare((xml,parts)=>{
    const [first,next]=sections(xml);
    register(parts,'word/header80.xml','header',null,sideText('hdr','Unused inspection slip'));
    return bodyFor(xml,[first,next,next]);
  });
  const file=join(project,tidal),source=unzipSync(readFileSync(file));
  await test.open();
  const start=await d.status(),body=w=>w.blocks.map(b=>b.text),initial=body(await d.word()),steps=[];
  const view=()=>evaluate(`Array.from(document.querySelectorAll('.document-body .office-page > header.word-page-story'),h=>({
    page:h.parentElement.dataset.documentPage,type:h.parentElement.dataset.wordStoryType,
    text:h.querySelector('p')?.textContent,number:h.querySelector('[data-word-page-field="PAGE"]')?.textContent,
    href:h.querySelector('a')?.getAttribute('href')}))`);
  const check=async(n,label,reopened=false)=>{
    await until(async()=>reopened||(await d.status()).cursor===start.cursor+n,'history '+n);
    const w=await d.word();
    assert.equal(w.sections.length,3);
    assert.deepEqual(body(w),initial);
    const current=w.sections.map(sec=>sec.headers.find(h=>h.type==='even'));
    const local=current[1].partPath;
    assert.equal(local===sources.even,n===0);
    assert.deepEqual(current.map(h=>[h.partPath,h.inherited]),[[sources.even,false],[local,!n],[local,true]]);
    const expected=Array.from({length:9},(_,i)=>{
      const page=i+1,type=slot(page);
      const edited=n===2&&page>=4&&type==='even';
      return {page:String(page),type,text:'Tidal intake · '+(edited?'local ':'')+textBySlot[type]+' · '+page+(type==='even'?' · Gate log':''),
        number:String(page),...(type==='even'?{href:'https://example.org/tidal-gate#observations'}:{})};
    });
    await idle(evaluate);
    assert.deepEqual(await view(),expected);
    if(label==='initial'||reopened){
      const pages=await test.pages('pages-'+label);
      assert.equal(pages.length,9);
      for(const p of pages){
        const h=p.stories.find(item=>item.kind==='header');
        const second=n>0&&p.physical>3&&p.storyType==='even';
        assert.equal(h.partPath,second?local:sources[p.storyType]);
        assert.equal(h.sourceSectionId,second?'word:section:1':'word:section:0');
      }
    }
    steps.push({label,n,paths:current.map(h=>h.partPath),pages:expected.map(p=>p.text)});
    test.report('three-sections',steps);
    return local;
  };
  await check(0,'initial');
  const h=region(6,'header'),link=h+active+' button[aria-label="链接到上一节"]';
  const position='Tidal intake · '.length;
  await d.clickGlyph(h+' p',position,[1,2]);
  await d.observe(link+'[aria-pressed=true]');
  await shot('three-before-link');
  await mouseClick(link);
  await d.observe(link+'[aria-pressed=false]');
  const fresh=await check(1,'unlinked');
  await d.clickGlyph(h+' p',position);
  await d.typing('local ');
  await check(2,'typed');
  await shot('three-local');
  for(const [label,n] of [['撤销',1],['撤销',0],['重做',1],['重做',2]]){
    await d.history(label);
    await check(n,label+n);
  }
  if(await evaluate('!!document.querySelector('+JSON.stringify(h+active)+')'))await d.press('Escape','Escape',27);
  await test.reopen();
  const final=await check(2,'reopened',true);
  const saved=unzipSync(readFileSync(file)),linked=path=>'word/_rels/'+path.slice(5)+'.rels';
  assert.equal(final,fresh);
  assert.deepEqual(diff(source,saved),[main,rels,types,final,linked(final)].sort());
  assert.match(strFromU8(saved[final]),/local /u);
  assert.equal(digest(saved['word/header80.xml']),digest(source['word/header80.xml']));
  const priorLinks=strFromU8(source[linked(sources.even)]);
  const currentLinks=strFromU8(saved[linked(final)]);
  for(const r of priorLinks.match(/<Relationship\b[^>]*\/>/gu))assert.ok(currentLinks.includes(r));
  const refs=sections(strFromU8(saved[main])).map(s=>s.match(/<w:headerReference\b[^>]*>/gu)??[]);
  assert.deepEqual(refs.map(r=>r.length),[3,1,0]);
  assert.match(refs[1][0],/w:type="even"/u);
  test.report('three-parts',{changed:diff(source,saved),original:digest(source[sources.even]),unused:digest(source['word/header80.xml'])});
  await shot('three-reopened');
  passed('FL-16');
}

export const checkMissingFirst=context=>missingVariant(context,'first');
export const checkMissingEven=context=>missingVariant(context,'even');
export const checkMissingDefault=context=>missingVariant(context,'default');

async function missingVariant(context,variant){
  const {evaluate,project,shot,passed}=context;
  const test=probe(context,tidal),d=localDocxDriver(context);
  const names=['first','even','default'];
  const headerId={first:'rFirst',even:'rEven',default:'rOdd'};
  const ref=(side,type,id)=>'<w:'+side+'Reference w:type="'+type+'" r:id="'+id+'"/>';
  const withRefs=(s,h,f)=>s.replace('<w:sectPr>','<w:sectPr>'+h+f);
  test.prepare((xml,parts)=>{
    const next=sections(xml)[1],others=names.filter(k=>k!==variant);
    for(const [i,type] of names.entries())register(parts,'word/footer'+(i+1)+'.xml','footer','f'+type,sideText('ftr','Report '+type));
    register(parts,'word/header9.xml','header','hBlank',sideText('hdr',''));
    register(parts,'word/footer9.xml','footer','fBlank',sideText('ftr',''));
    const configured=list=>withRefs(next,list.map(k=>ref('header',k,headerId[k])).join(''),list.map(k=>ref('footer',k,'f'+k)).join(''));
    // Missing source, explicit content, inherited content, explicit blank,
    // then inherited blank. The two other variants remain independently active.
    const blank=withRefs(next,ref('header',variant,'hBlank'),ref('footer',variant,'fBlank'));
    return bodyFor(xml,[configured(others),configured([variant]),next,blank,next]);
  });
  const doc=join(project,tidal),before=digest(readFileSync(doc));
  await test.open();
  const word=await d.word(),pages=await test.pages('variant-'+variant);
  assert.equal(word.sections.length,5);assert.equal(pages.length,15);
  const display=await evaluate(`Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),page=>{
    const get=kind=>{
      const r=page.querySelector(':scope > '+kind+'.word-page-story');
      return {empty:r.hasAttribute('data-empty'),text:r.textContent.replace(/[\\u200B\\uFEFF]/gu,'').trim()};
    };
    return {header:get('header'),footer:get('footer')};
  })`);
  test.report('display-'+variant,display);
  const cases=[];
  for(const p of pages){
    const section=Math.floor((p.physical-1)/3),type=slot(p.physical),selected=variant===type;
    assert.equal(p.storyType,type);
    const owner=!selected?0:section===0?-1:section<3?1:3;
    const blank=owner===3;
    for(const side of ['header','footer']){
      const source=p.stories.find(s=>s.kind===side);
      const model=word.sections[section][side+'s'].find(s=>s.type===type);
      const painted=display[p.physical-1][side];
      assert.equal(painted.empty,owner<0);
      if(owner<0){
        assert.equal(model,undefined);assert.equal(source,undefined);
        assert.equal(painted.text,'');
        continue;
      }
      const path=blank?'word/'+side+'9.xml':side==='header'?sources[type]:'word/footer'+(names.indexOf(type)+1)+'.xml';
      assert.equal(source.partPath,path);assert.equal(model.partPath,path);
      assert.equal(source.sourceSectionId,'word:section:'+owner);
      assert.equal(model.inherited,section!==owner);
      assert.equal(source.inherited,section!==owner);
      if(blank)assert.equal(painted.text,'');
      else if(side==='footer')assert.equal(painted.text,'Report '+type);
      else assert.ok(painted.text.startsWith('Tidal intake · '+textBySlot[type]+' · '+p.physical),JSON.stringify(painted));
    }
    if(selected)cases.push([p.physical,section,owner,display[p.physical-1]]);
  }
  assert.equal(cases.length,5);
  await d.clickGlyph(d.line('E0000000'),3);
  await shot('missing-'+variant);
  const state=await d.status();
  assert.equal(state.cursor,0);assert.equal(state.dirty,false);
  assert.equal(digest(readFileSync(doc)),before);
  test.report('variant-check',{variant,cases,sha:before});
  passed('FL-17-'+variant);
}

export const footerGeometryFixtures=[tidal,'docx-23-valve-marker-pictures.docx'];

export async function checkTallFooter(context){
  const {evaluate,project,shot,until,passed}=context;
  const test=probe(context,tidal),d=localDocxDriver(context);
  const path=join(project,tidal),footer='word/footer1.xml';
  test.prepare((xml,parts)=>{
    const picture=embeddedPicture(context,parts,'word/_rels/footer1.xml.rels',true);
    register(parts,footer,'footer','rFooter',sideText('ftr','Footer sentinel').replace('</w:ftr>',
      '<w:p><w:r>'+picture+'</w:r></w:p></w:ftr>'));
    const lines=Array.from({length:5},(_,i)=>'<w:p><w:r><w:t>Maintenance note '+(i+1)+'</w:t></w:r></w:p>').join('');
    parts[sources.first]=strToU8(strFromU8(parts[sources.first]).replace('</w:hdr>',lines+'</w:hdr>'));
    return xml.replace('<w:type ','<w:footerReference w:type="first" r:id="rFooter"/><w:type ');
  });
  const original=unzipSync(readFileSync(path));
  await test.open();
  const baseline=await d.status(),history=[];
  const geometry=async(label,changed)=>{
    const pages=await test.pages('layout-'+label);
    assert.equal(pages.length,6);
    const rects=await evaluate(`Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),p=>{
      const page=p.getBoundingClientRect(),h=p.querySelector('header'),f=p.querySelector('footer');
      const body=Array.from(p.querySelectorAll('p[data-paragraph]')).filter(q=>!q.closest('header,footer'));
      const image=f?.querySelector('img');
      return {height:page.height,headerEnd:h.getBoundingClientRect().bottom-page.top,
        top:body[0].getBoundingClientRect().top-page.top,end:body.at(-1).getBoundingClientRect().bottom-page.top,
        footerStart:image?f.getBoundingClientRect().top-page.top:undefined,image:image?.getBoundingClientRect().height,
        text:f?.querySelector('p')?.textContent};
    })`);
    test.report('geometry-'+label,rects);
    for(const [i,p] of pages.entries()){
      const r=rects[i],f=p.stories.find(k=>k.kind==='footer'),{top,bottom}=p.metrics;
      assert.equal(r.height,p.paper.height);
      assert.ok(Math.abs(r.top-top)<.25,JSON.stringify({r,top,bottom}));
      assert.ok(r.end<=r.height-bottom+.25);
      if(i!==0&&i!==3){
        assert.equal(f,undefined);
        assert.equal(top,96);assert.equal(bottom,96);
        continue;
      }
      assert.equal(f.partPath,footer);assert.equal(f.inherited,i===3);
      assert.equal(f.sourceSectionId,'word:section:0');
      assert.ok(top>96&&bottom>96&&r.image>96);
      assert.equal(Math.ceil(r.headerEnd),top);
      assert.equal(Math.ceil(r.height-r.footerStart),bottom);
      assert.equal(r.text,changed?'Footer checked sentinel':'Footer sentinel');
    }
    return rects.map(({text,...rest})=>rest);
  };
  const check=async(label,changed,reopened=false)=>{
    const after=await until(async()=>{
      const state=await d.status();
      if(!reopened&&state.cursor!==baseline.cursor+Number(changed))return;
      const view=await evaluate(`Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),p=>p.querySelector(':scope > footer.word-page-story p')?.textContent??'')`);
      const expected=changed?'Footer checked sentinel':'Footer sentinel';
      if(view.length===6&&view[0]===expected&&view[3]===expected)return {label,cursor:state.cursor,dirty:state.dirty,view};
    },'shared footer '+label);
    assert.deepEqual(after.view.filter(Boolean),[after.view[0],after.view[3]]);
    const w=await d.word();
    assert.deepEqual(w.sections.map(s=>s.footers.map(f=>[f.partPath,f.inherited])),[[[footer,false]],[[footer,true]]]);
    history.push(after);
    test.report('footer-history',history);
  };
  const initial=await geometry('before',false);
  await check('before',false);
  const f=region(4,'footer');
  await d.clickGlyph(f+' p',7,[1,2]);
  await d.observe(f+active);
  await d.clickGlyph(f+' p',7);
  await d.typing('checked ');
  await check('typed',true);
  await shot('footer-typed');
  await d.history('撤销');await check('undo',false);
  await d.history('重做');await check('redo',true);
  if(await evaluate('!!document.querySelector('+JSON.stringify(f+active)+')'))await d.press('Escape','Escape',27);
  await test.reopen();
  await check('reopened',true,true);
  assert.deepEqual(await geometry('reopened',true),initial);
  const saved=unzipSync(readFileSync(path)),changed=diff(original,saved);
  assert.deepEqual(changed,[footer]);
  assert.match(strFromU8(saved[footer]),/checked /u);
  test.report('footer-parts',{changed,media:digest(saved['word/media/test-picture.png']),relationship:digest(saved['word/_rels/footer1.xml.rels'])});
  await shot('footer-reopened');
  passed('LY-10');
}

const mixed='docx-02-mixed-sections.docx';
export const storyBookFixtures=[handbook];
export const storyMixedFixtures=[mixed];
export const checkNumbersTidal=context=>checkNumbers(context,tidal,'D108');
export const checkNumbersBook=context=>checkNumbers(context,handbook,'D008');
export const checkNumbersMixed=context=>checkNumbers(context,mixed,'D009');

async function checkNumbers(context,name,id){
  const {project,evaluate,mouseClick,until,shot,passed,resize}=context;
  const d=localDocxDriver(context),test=probe(context,name);
  const file=join(project,name),mirror=id!=='D108',target=mirror?1:6;
  if(id==='D009'){
    // D009 has only one page before the first section boundary. Keep all
    // original relationships and settings. Force a second page of that section.
    test.prepare(xml=>xml.replace(/(<w:p[ >][\s\S]*?<\/w:p>)/u,
      '$1<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page</w:t></w:r></w:p>'));
  }
  const original=unzipSync(readFileSync(file));
  await resize(1780,982);
  await d.scenario(name);
  const base=await d.word(),baseline=await d.status();
  const section=mirror?0:1;
  const summary=w=>w.sections.map(s=>s.footers.map(f=>({slot:f.type,file:f.partPath,inherited:f.inherited,
    fields:f.blocks.map(b=>[b.text,b.paragraphFormat?.alignment,b.runs?.filter(r=>r.field==='PAGE').length])})));
  const sample=async()=>evaluate(`Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),p=>{
    const f=p.querySelector(':scope > footer.word-page-story'),mark=f?.querySelector('[data-word-page-field="PAGE"]');
    const paragraph=mark?.closest('p'),line=paragraph?.getBoundingClientRect(),rect=mark?.getBoundingClientRect();
    // A labelled PAGE aligns its entire paragraph. Measure the digit separately
    // to prove that the original prefix is still on the same line.
    const content=new Range();
    if(paragraph)content.selectNodeContents(paragraph);
    const text=paragraph&&content.getBoundingClientRect();
    return {page:Number(p.dataset.documentPage),section:p.dataset.wordSection,
      text:f?.querySelector('p')?.textContent??'',numbers:f?.querySelectorAll('[data-word-page-field="PAGE"]').length??0,
      number:mark?.textContent,left:line&&text.left-line.left,right:line&&line.right-text.right,
      fieldLeft:line&&rect.left-line.left,fieldRight:line&&line.right-rect.right};
  })`);
  const report={original:summary(base),pages:await sample(),menus:[],history:[]};
  const record=()=>test.report('number-presets',report);
  record();
  const click=async selector=>{await d.observe(selector);await mouseClick(selector);await idle(evaluate)};
  const menu='.word-number-presets',option=mirror?'outside':'center';
  const pick=menu+' [data-story=footer][data-position='+option+']';
  const inspect=async label=>{
    await click(button('页码预设'));
    await d.observe(menu);
    const snapshot=await evaluate(`(()=>{
      const box=document.querySelector('.word-number-presets');
      return {presets:[...box.querySelectorAll('[data-position]')].map(b=>({
        label:b.ariaLabel,story:b.dataset.story,position:b.dataset.position,selected:b.ariaPressed==='true',
        aligns:[...b.querySelectorAll('.word-number-preview>span>span')].map(m=>m.style.textAlign),
        edge:getComputedStyle(b.querySelector('.word-number-preview>span')).alignItems})),
        removal:box.querySelector('.word-number-blank')?.closest('button')?.ariaLabel,
        settings:box.querySelector('button[aria-label="页码…"]')?.ariaLabel};
    })()`);
    report.menus.push({label,...snapshot});
    record();
    await shot(id+'-numbers-'+label);
    assert.equal(snapshot.presets.length,10);
    for(const [i,b] of snapshot.presets.entries()){
      assert.equal(b.story,i<5?'header':'footer');
      assert.equal(b.edge,i<5?'normal':'end');
      const side=['left','center','right','inside','outside'][i%5];
      assert.equal(b.position,side);
      assert.deepEqual(b.aligns,side==='inside'?['right','left']:side==='outside'?['left','right']:[side]);
    }
    assert.equal(snapshot.removal,'删除页码');assert.equal(snapshot.settings,'页码…');
    const active=snapshot.presets.filter(v=>v.selected).map(v=>[v.story,v.position]);
    assert.deepEqual(active,label==='initial'?[[mirror?'footer':'header','left']]:[['footer',option]]);
  };
  await d.observe(page(target)+' p[data-word-paper-text]');
  await d.clickGlyph(page(target)+' p[data-word-paper-text]',2);
  await click(tab('insert'));
  if(mirror){
    await click(button('页眉'));
    await d.observe(region(target,'header')+active);
  }
  await inspect('initial');
  await click(pick);
  const check=async(label,changed,reopened=false)=>{
    const history=await until(async()=>{
      const status=await d.status();
      if(!reopened&&status.cursor!==baseline.cursor+Number(changed))return;
      return {label,cursor:status.cursor,dirty:status.dirty};
    },'page number history '+label);
    const w=await d.word();
    const footers=summary(w);
    await idle(evaluate);
    if(label==='applied'){
      report.applied={footers,pages:await sample(),even:w.evenAndOddHeaders};
      record();
      await shot(id+'-numbers-applied');
    }
    const pages=await until(async()=>{
      const pages=await sample();
      if(pages.length!==report.pages.length)return;
      if(!changed)return pages.every((p,i)=>p.number===report.pages[i].number&&p.text===report.pages[i].text)?pages:undefined;
      return mirror?pages[0]?.right<2&&pages[1]?.left<2&&pages:pages[5]?.number==='6'&&pages;
    },'rendered numbers '+label);
    report.history.push({...history,footers,pages});
    record();
    if(!changed){
      assert.deepEqual(footers,report.original);
      assert.equal(w.evenAndOddHeaders,base.evenAndOddHeaders);
      return;
    }
    for(const [slotName,align] of mirror?[['default','right'],['even','left']]:[['even','center']]){
      const f=footers[section].find(v=>v.slot===slotName);
      assert.equal(f.inherited,false);
      assert.deepEqual(f.fields.filter(line=>line[2]).map(line=>line.slice(1)),[[align,1]]);
    }
    if(mirror){
      assert.equal(w.evenAndOddHeaders,true);
      for(const [i,p] of pages.slice(0,2).entries()){
        assert.equal(p.section,'word:section:0');
        assert.equal(p.numbers,1);assert.equal(p.number,String(i+1));
        assert.equal(p.text,'Echo Ink QA  ·  '+p.number);
        assert.ok(Math.abs(i?p.left:p.right)<2);
        assert.ok(p.fieldLeft-p.left>30 && Math.abs(p.fieldRight-p.right)<2);
      }
    }else{
      assert.deepEqual(pages.map(p=>p.numbers),[0,0,0,0,0,1]);
      assert.equal(pages[5].number,'6');
      assert.ok(Math.abs(pages[5].left-pages[5].right)<2);
    }
    assert.deepEqual(w.blocks.map(b=>b.text),base.blocks.map(b=>b.text));
  };
  await check('applied',true);
  const f=region(target,'footer')+active;
  await d.observe(f+' .word-page-number-actions:not([hidden])');
  await d.observe(button('转到页脚')+'[aria-pressed=true]');
  report.caret=await d.cursor();
  record();
  report.controls=await evaluate(`(()=>{
    const box=document.querySelector('[data-word-story-active]');
    const number=box.querySelector('.word-page-number-actions').getBoundingClientRect();
    const story=box.querySelector('.word-story-editor-controls').getBoundingClientRect();
    return {number:number.toJSON(),story:story.toJSON(),separate:number.right<=story.left||number.bottom<=story.top||story.bottom<=number.top||story.right<=number.left};
  })()`);
  record();
  assert.ok(report.controls.separate);
  await shot(id+'-numbers-target');
  assert.equal(report.caret.page,target);
  assert.ok(report.caret.visible&&report.caret.id.includes('/footer/'));
  assert.ok(await evaluate('document.querySelector('+JSON.stringify(f+' [data-word-page-field="PAGE"]')+').closest("p").contains(getSelection().focusNode)'));
  await inspect('selected');
  if(!mirror){
    const before=await d.status();
    await click(menu+' button[aria-label="页码…"]');
    await d.fill('side','remove');
    report.empty=await evaluate(`(()=>{
      const sample=document.querySelectorAll('dialog.word-settings[open] .word-number-sample');
      return {pages:sample.length,content:sample[0]?.textContent,marks:sample[0]?.querySelectorAll('strong').length};
    })()`);
    record();
    assert.deepEqual(report.empty,{pages:1,content:'',marks:0});
    await shot(id+'-numbers-blank');
    await d.press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector("dialog.word-settings[open]")'),'dismiss detailed settings');
    const after=await d.status();
    assert.deepEqual([after.cursor,after.revision],[before.cursor,before.revision]);
  }else await d.press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector(".word-number-presets")'),'dismiss gallery');
  await d.history('撤销');await check('undo',false);
  await d.history('重做');await check('redo',true);
  await test.reopen();
  await check('reopened',true,true);
  if(await evaluate('!!document.querySelector(\'button.document-mode[aria-label="编辑"]\')'))await mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe(page(target)+' p[data-word-paper-text]');
  await d.clickGlyph(page(target)+' p[data-word-paper-text]',2);
  await click(tab('insert'));
  await inspect('saved');
  const saved=unzipSync(readFileSync(file));
  report.changed=diff(original,saved);
  for(const h of Object.keys(original).filter(v=>/^word\/header\d+\.xml$/u.test(v)))assert.equal(digest(saved[h]),digest(original[h]));
  for(const f of report.history.at(-1).footers[section]){
    const xml=strFromU8(saved[f.file]);
    assert.match(xml,/\bPAGE\b/u);
    if(mirror)assert.match(xml,/Echo Ink QA/u);
  }
  record();
  passed(mirror?'UI-S036':'UI-T123');
}

export const checkSwitchBook=context=>checkSwitch(context,handbook,'D008');
export const checkSwitchMixed=context=>checkSwitch(context,mixed,'D009');

async function checkSwitch(context,name,id){
  const {project,evaluate,mouseClick,shot,passed,resize,until}=context;
  const test=probe(context,name),d=localDocxDriver(context),file=join(project,name);
  const savedSource=unzipSync(readFileSync(file));
  await resize(1780,980);await d.scenario(name);
  const base=await d.word(),start=await d.status(),report={positions:[],steps:[]};
  const record=()=>test.report('switch',report);
  const first=w=>w.sections[0];
  const story=(w,side)=>first(w)[side+'s'].find(f=>f.type==='default');
  const body=w=>w.blocks.map(b=>b.text);
  const summarize=w=>({header:story(w,'header')?.blocks[0].text??'',footer:story(w,'footer')?.blocks[0].text,
    fields:story(w,'footer')?.blocks[0].runs.filter(r=>r.field==='PAGE').length});
  const original=summarize(base);
  assert.match(original.footer,/Echo Ink QA/u);assert.equal(original.fields,1);
  const check=async(label,pos,reopened=false)=>{
    await until(async()=>reopened||(await d.status()).cursor===start.cursor+pos,label);
    const w=await d.word(),actual=summarize(w),status=await d.status();
    await until(()=>evaluate(`(()=>{
      const p=document.querySelector('.document-body .office-page[data-document-page="1"]');
      return (p?.querySelector('header p')?.textContent??'')===${JSON.stringify(actual.header)}
        &&p?.querySelector('footer p')?.textContent===${JSON.stringify(actual.footer)};
    })()`),'visible first-page stories '+label);
    const pages=await evaluate(`Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),p=>({
      header:p.querySelector('header p')?.textContent??'',footer:p.querySelector('footer p')?.textContent??'',
      number:p.querySelector('footer [data-word-page-field="PAGE"]')?.textContent}))`);
    report.steps.push({label,cursor:status.cursor,dirty:status.dirty,...actual,pages});record();
    assert.deepEqual(body(w),body(base));
    assert.deepEqual(actual,{...original,header:(pos>=1?'手册':'')+original.header,
      footer:pos===2?original.footer.replace('Echo Ink QA','Echo Ink QA复核'):original.footer});
    assert.equal(pages[0].header,actual.header);
    assert.equal(pages[0].number,'1');
    if(id==='D008')assert.deepEqual(pages.map(p=>p.number),pages.map((_,i)=>String(i+1)));
  };
  const click=async s=>{await d.observe(s);await mouseClick(s);await idle(evaluate)};
  const verify=async(side,label)=>{
    await d.observe(region(1,side)+active);
    const pt=await d.cursor();
    const visible=await evaluate(`(()=>{
      const node=document.querySelector('[data-word-story-active] p'),r=node.getBoundingClientRect();
      const pane=node.closest('.document-body').getBoundingClientRect();
      return node.contains(getSelection().focusNode)&&document.activeElement.classList.contains('document-body')&&r.top>=pane.top-1&&r.bottom<=pane.bottom+1;
    })()`);
    report.positions.push({side,label,pt,visible});record();
    assert.equal(pt.page,1);
    assert.equal(pt.offset,0);
    assert.ok(pt.id.includes('/'+side+'/')&&visible);
    await d.observe(button('转到'+(side==='header'?'页眉':'页脚'))+'[aria-pressed=true]');
    if(side==='footer')assert.match(await d.text(region(1,side)+' p'),/Echo Ink QA/u);
  };
  await d.clickGlyph(page(1)+' p[data-word-paper-text]',2);
  await click(tab('insert'));await click(button('页眉'));
  await verify('header','start');
  for(const side of ['页脚','页眉','页脚']){
    await click(button('转到'+side));
    await verify(side==='页脚'?'footer':'header','switch');
  }
  await check('before',0);
  await click(button('页眉菜单'));
  await shot(id+'-edit-header-menu');
  await click('[role="menuitem"][aria-label="编辑页眉"]');
  await verify('header','edit');
  await d.typing('手册');
  await check('header',1);
  await shot(id+'-edit-header');
  await click(button('页脚菜单'));
  await shot(id+'-edit-footer-menu');
  await click('[role="menuitem"][aria-label="编辑页脚"]');
  await verify('footer','edit');
  await d.clickGlyph(region(1,'footer')+' p','Echo Ink QA'.length);
  await d.typing('复核');
  await check('footer',2);
  await shot(id+'-edit-footer');
  for(const [label,n] of [['撤销',1],['撤销',0],['重做',1],['重做',2]]){
    await d.history(label);
    await check(label+n,n);
  }
  await test.reopen();
  await check('reopened',2,true);
  const saved=unzipSync(readFileSync(file)),w=await d.word();
  const hp=story(w,'header').partPath,fp=story(w,'footer').partPath;
  const changed=diff(savedSource,saved);report.changed=changed;record();
  assert.deepEqual(changed,[hp,fp,...(id==='D008'?[main,types,rels]:[])].sort());
  assert.match(strFromU8(saved[hp]),/手册/u);
  const source=strFromU8(saved[fp]);
  assert.match(source,/复核/u);
  assert.match(source,/<w:fldSimple\b[^>]+w:instr="PAGE"/u);
  passed('UI-S019','UI-S032','UI-S034');
}
