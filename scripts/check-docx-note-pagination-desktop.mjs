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
// LY-13, FL-20..22. Work on private file-tree copies of D023 and D006.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,strToU8,unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const occupancyFixtures=['docx-12-footnotes-across-pages.docx'];
export const scopesFixtures=['comparison-footnote-numbering-scopes.docx'];
const notesPart='word/footnotes.xml';
const mainPart='word/document.xml';
const digest=v=>createHash('sha256').update(v).digest('hex');
const pid=i=>'7100000'+i;
const page='<w:pageBreakBefore/>';
const marker=i=>'<w:r><w:footnoteReference w:id="'+i+'"/></w:r>';
const text=t=>'<w:r><w:t>'+t+'</w:t></w:r>';
const field=name=>'<w:fldSimple w:instr="'+name+'">'+text('999')+'</w:fldSimple>';
const section=(restart='',height=7080)=>'<w:sectPr>'+
  (restart?'<w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="'+restart+'"/></w:footnotePr>':'')+
  '<w:type w:val="nextPage"/><w:pgSz w:w="8640" w:h="'+height+'"/>'+
  '<w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>';
const para=(i,runs,before='',sect='')=>'<w:p w14:paraId="'+pid(i)+'"><w:pPr>'+before+
  '<w:widowControl w:val="0"/><w:snapToGrid w:val="0"/>'+
  '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/>'+sect+'</w:pPr>'+runs+'</w:p>';
function observePages(){
  const link=(node,key)=>document.getElementById(node.getAttribute('href')?.slice(1))?.dataset[key];
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),sheet=>{
    const origin=sheet.getBoundingClientRect().top;
    const all=selector=>Array.from(sheet.querySelectorAll(selector));
    const box=node=>{
      const b=node.getBoundingClientRect();
      return {top:b.top-origin,height:b.height,bottom:b.bottom-origin};
    };
    const body=all('p[data-paragraph]').filter(p=>!p.closest('.word-page-notes,[data-word-story]'));
    const band=sheet.querySelector('.word-page-notes');
    const sep=band?.querySelector('[data-word-note-separator]');
    const notice=band?.querySelector('[data-word-note-notice]');
    return {page:Number(sheet.dataset.documentPage),label:sheet.dataset.pageLabel,section:sheet.dataset.wordSection,
      body:body.map(p=>({id:p.dataset.paragraph,text:p.textContent,offset:Number(p.dataset.wordFragmentStart||0),...box(p)})),
      fields:all('[data-word-page-field]').map(el=>[el.dataset.wordPageField,el.textContent]),
      refs:all('a[data-word-note-ref]').map(el=>({id:el.dataset.wordNoteRef,label:el.textContent,target:link(el,'wordNoteKey'),...box(el)})),
      band:band&&box(band),
      sep:sep&&{kind:sep.dataset.wordNoteSeparator,text:sep.textContent,...box(sep)},
      notice:notice&&{text:notice.textContent,...box(notice)},
      parts:all('[data-word-note-key]').map(entry=>{
        const back=entry.querySelector('a[data-word-note-back]');
        return {id:entry.dataset.wordNoteKey,continued:entry.hasAttribute('data-word-footnote-continuation'),
          back:back&&{id:back.dataset.wordNoteBack,label:back.textContent,target:link(back,'wordNoteRef')},
          text:entry.querySelector('.word-note-content').textContent,
          spans:Array.from(entry.querySelectorAll('[data-word-note-paragraph]'),p=>({id:p.dataset.paragraph,
            part:p.dataset.wordNoteParagraph,offset:Number(p.dataset.wordFragmentStart||0),length:p.textContent.length})),...box(entry)};
      })};
  });
}
async function setup(context,name,body,omit,prepareNote=xml=>xml) {
  const {evaluate,project,until,shot,savedChecklistSamples:out}=context;
  const test=probe(context,name),driver=localDocxDriver(context);
  const file=join(project,name);
  const bytes=()=>readFileSync(file);
  const source=digest(bytes());
  test.prepare((xml,parts)=>{
    const notes=strFromU8(parts[notesPart]).replace(/<w:footnote\b[^>]*w:id="([0-9]+)"[^>]*>[\s\S]*?<\/w:footnote>/gu,
      (m,n)=>omit.includes(Number(n))?'':m);
    parts[notesPart]=strToU8(prepareNote(notes));
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
  });
  const input=bytes(),prepared=digest(input);
  await test.open();
  const inspect=()=>evaluate('('+observePages.toString()+')()');
  const word=driver.word;
  const view=async (label)=>{
    await until(async()=>{
      try {
        const first=await test.read({scope:'page',page:1,limit:1});
        return first.metrics&&first.pageCount===(await inspect()).length;
      }catch(error){if(!/排版|页面|布局|分页/u.test(String(error)))throw error}
    },'current layout '+label);
    const pages=await test.pages(label);
    const paper=await inspect();
    const state=await word(),{revision,cursor}=await driver.status();
    const notes=state.footnotes.map(n=>({id:n.id,text:n.text,blocks:n.blocks.map(b=>[b.id,b.text])}));
    const numbering=state.sections.map(s=>s.noteNumbering?.footnote);
    const reflow=await evaluate('JSON.parse(document.querySelector(".office-page[data-document-page]")?.dataset.wordReflow||"null")');
    const report={source,prepared,disk:digest(bytes()),revision,cursor,paper,notes,numbering,reflow};
    test.report(label+'-paper',report);
    console.log(label,JSON.stringify(paper.map(p=>[p.page,p.fields.map(f=>f[1]),p.refs.map(r=>r.id+'='+r.label),p.parts.map(t=>t.text.length)])));
    checkGeometry(paper,pages,notes);
    return {...report,pages};
  };
  const picture=async(label,page)=>{
    await evaluate('document.querySelector(\'.document-body .office-page[data-document-page="'+page+'"]\').scrollIntoView({block:"center"})');
    await shot(label);
  };
  const history=async(direction)=>{
    const before=(await driver.status()).cursor;
    await driver.history(direction);
    await until(async()=>(await driver.status()).cursor===before+(direction==='撤销'?-1:1),direction);
  };
  const reopen=async(label)=>{
    const id=await context.activeDocument();
    await test.reopen();
    assert.notEqual(await context.activeDocument(),id);
    if(out)writeFileSync(join(out,label+'.docx'),bytes());
    const edit='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await context.mouseClick(edit);
    await driver.observe('.document-body[data-word-paper-editor]');
  };
  async function replay(label,prior,changed) {
    const compare=async(stage,expected)=>{
      const current=await view(label+'-'+stage);
      assert.deepEqual(current.paper,expected.paper,stage+' page geometry, links and labels');
      assert.deepEqual(current.numbering,expected.numbering,stage+' section numbering');
      assert.deepEqual(current.notes.map(n=>[n.id,n.text]),expected.notes.map(n=>[n.id,n.text]),stage+' note ids and text');
      return current;
    };
    assert.equal(changed.cursor,prior.cursor+1,label);
    await history('撤销');
    const undo=await compare('undo',prior);
    assert.equal(undo.cursor,prior.cursor);
    await history('重做');
    const redo=await compare('redo',changed);
    assert.equal(redo.cursor,changed.cursor);
    await reopen(label);
    const cold=await compare('cold',changed);
    const parts=unzipSync(bytes()),base=unzipSync(input);
    const changedParts=Object.keys(parts).filter(k=>!base[k]||!Buffer.from(base[k]).equals(parts[k]));
    assert.deepEqual(Object.keys(parts).sort(),Object.keys(base).sort());
    const settings='word/settings.xml';
    assert.ok(changedParts.every(k=>k===mainPart||k===notesPart||k===settings),changedParts.join());
    const xml=strFromU8(parts[mainPart]),foot=strFromU8(parts[notesPart]);
    if(changedParts.includes(settings)){
      // Referencing a new continuation notice also registers the special
      // stories in settings, independently of the section numbering options.
      const normalized=part=>strFromU8(part).replace(/<\?xml[^>]*>/u,'')
        .replace(/<w:footnote w:id="-?\d+"\/>/gu,'').replace('<w:footnotePr></w:footnotePr>','');
      assert.equal(normalized(parts[settings]),normalized(base[settings]));
      const special=Array.from(strFromU8(parts[settings]).matchAll(/<w:footnote w:id="(-?\d+)"\/>/gu),m=>m[1]);
      assert.deepEqual(special.sort(),(foot.includes(notice)?['-1','-2','0']:['-1','0']));
    }
    const refs=Array.from(xml.matchAll(/<w:footnoteReference\b[^>]*w:id="([^"]+)"/gu),m=>m[1]);
    assert.deepEqual(refs,cold.paper.flatMap(p=>p.refs.map(r=>r.id.split(':')[1])));
    for(const id of refs)assert.ok(foot.includes('w:id="'+id+'"'));
    test.report(label+'-package',{changedParts,refs,body:digest(parts[mainPart]),notes:digest(parts[notesPart])});
    return {cold,xml,foot};
  }
  return {...test,word,view,picture,replay};
}
const target={noteType:'footnote',noteId:'1'};
const tokens=n=>Array.from({length:n},(_,i)=>'Part'+(1000+i)).join(' ');
const notice='Continued on this page';

function checkGeometry(paper,pages,notes){
  assert.equal(paper.length,pages.length);
  const close=(x,y)=>assert.ok(Math.abs(x-y)<.26,JSON.stringify([x,y]));
  for(const [i,sheet] of paper.entries()) {
    const {metrics,paper:page,physical,label}=pages[i];
    assert.equal(sheet.page,physical);
    assert.equal(sheet.label,label);
    assert.ok(metrics.bodyHeight+metrics.notesHeight<=page.height-metrics.top-metrics.bottom+.26);
    close(metrics.notesHeight,sheet.band?.height??0);
    const bottom=Math.max(metrics.top,...sheet.body.map(b=>b.bottom));
    if(!sheet.parts.length) {
      assert.ok(!sheet.band&&!sheet.sep&&!sheet.notice);
      continue;
    }
    assert.ok(bottom<=sheet.band.top+.25);
    close(sheet.band.top,sheet.sep.top);
    close(sheet.band.bottom,page.height-metrics.bottom);
    close(sheet.parts[0].top,sheet.sep.bottom);
    close(sheet.parts.at(-1).bottom,sheet.band.bottom);
    assert.ok(sheet.sep.height>0);
    for(const r of sheet.refs) {
      assert.equal(r.target,r.id);
      assert.ok(r.bottom<=sheet.band.top);
    }
    for(const [j,n] of sheet.parts.entries()) {
      if(j)close(n.top,sheet.parts[j-1].bottom);
      assert.ok(n.height>0);
      if(!n.continued)assert.deepEqual(n.back,{id:n.id,label:sheet.refs.find(r=>r.id===n.id)?.label,target:n.id});
      else assert.ok(!n.back);
    }
  }
  const refs=paper.flatMap(p=>p.refs.map(r=>r.id));
  assert.deepEqual(paper.flatMap(p=>p.parts.filter(n=>n.back).map(n=>n.id)),refs);
  for(const n of notes){
    const id='footnote:'+n.id;
    const entries=paper.flatMap(p=>p.parts.filter(t=>t.id===id));
    assert.ok(entries.length,id);
    const actual=entries.map(t=>t.text).join('');
    assert.equal(actual,n.blocks.map(b=>b[1]).join(''));
    assert.equal(actual.replace(/^\t/u,''),n.text);
    let offset=0;
    for(const span of entries.flatMap(t=>t.spans)){
      assert.equal(span.id,'word:'+id+'/paragraph/0');
      assert.equal(span.offset,offset);
      offset+=span.length;
    }
    assert.equal(offset,actual.length);
  }
}
function occupiedBody() {
  const first=para(0,[field('PAGE'),field('NUMPAGES'),field('PAGEREF End')].join(text('|')));
  const lead=Array.from({length:6},(_,i)=>para(1+i,text('Row '+(1+i)))).join('');
  const tail=para(7,text('A')+'<w:r><w:br/></w:r>'+text('B')+'<w:r><w:br/></w:r>'+
    '<w:bookmarkStart w:id="24" w:name="End"/>'+text('Final')+marker(1)+'<w:bookmarkEnd w:id="24"/>');
  return first+lead+tail+section();
}
function checkLanding(view,anchor){
  const sheets=view.paper;
  assert.deepEqual(sheets.flatMap(p=>p.refs.map(r=>[p.page,r.id,r.label])),anchor?[[anchor,'footnote:1','1']]:[]);
  assert.deepEqual(sheets[0].fields.map(f=>f[1]),['1',String(sheets.length),String(anchor||1)]);
  const tail=sheets.flatMap(p=>p.body.filter(b=>b.id==='word:para:'+pid(7)));
  assert.equal(tail.map(b=>b.text).join(''),'A\nB\nFinal'+(anchor?'1':''));
  assert.deepEqual(view.pages.flatMap(p=>p.items.filter(t=>t.paragraphId==='word:para:'+pid(7))).map(t=>t.text).join(''),'A\nB\nFinal');
  if(anchor){
    const sheet=sheets[anchor-1];
    const last=sheet.body.at(-1),ref=sheet.refs[0];
    assert.ok(last.text.endsWith('Final1')&&last.bottom-32<=ref.top&&ref.bottom<=last.bottom);
    assert.equal(sheet.parts[0].id,ref.id);
    assert.equal(sheet.sep.kind,'separator');
    assert.equal(sheet.sep.text,'Calibration footnotes');
  }
}
export async function checkNoteOccupancy(context) {
  const test=await setup(context,occupancyFixtures[0],occupiedBody(),[2]);
  const short=await test.view('short');
  checkLanding(short,1);
  assert.equal(short.paper.length,1);
  await test.picture('short',1);
  await test.edit({kind:'word.updateNote',...target,text:tokens(20)});
  const grown=await test.view('grown');
  checkLanding(grown,2);
  assert.equal(grown.paper.length,2);
  assert.equal(grown.paper[1].body[0].text,'Final1');
  assert.ok(!grown.paper[0].band);
  await test.picture('grown',2);
  const {cold:medium}=await test.replay('grown',short,grown);
  await test.edit({kind:'document.batch',commands:[
    {kind:'word.updateNoteSpecialStory',noteType:'footnote',storyKind:'continuation-notice',text:notice},
    {kind:'word.updateNote',...target,text:tokens(440)},
  ]});
  const long=await test.view('long');
  checkLanding(long,1);
  assert.ok(long.paper.length>=3);
  assert.equal(long.notes[0].text,tokens(440));
  for(const sheet of long.paper.slice(1)){
    assert.equal(sheet.sep.kind,'continuation-separator');
    assert.equal(sheet.sep.text,'Calibration footnote continued'+notice);
    assert.equal(sheet.notice.text,notice);
    assert.ok(sheet.sep.height>long.paper[0].sep.height && sheet.notice.height>0);
    assert.ok(sheet.notice.top>=sheet.sep.top && sheet.notice.bottom<=sheet.sep.bottom);
    assert.ok(sheet.parts.length===1 && sheet.parts[0].continued);
  }
  await test.picture('long-first',1);
  await test.picture('long-next',2);
  const {cold:continued,foot}=await test.replay('long',medium,long);
  assert.ok(foot.includes(notice));
  await test.edit({kind:'word.deleteNote',...target});
  const removed=await test.view('removed');
  checkLanding(removed,0);
  assert.equal(removed.notes.length,0);
  assert.equal(removed.paper.length,1);
  assert.equal(removed.paper[0].body.at(-1).bottom,short.paper[0].body.at(-1).bottom);
  await test.picture('removed',1);
  const saved=await test.replay('removed',continued,removed);
  assert.doesNotMatch(saved.foot,/<w:footnote\b[^>]*w:id="1"/u);
  assert.ok(saved.foot.includes(notice));
  context.passed('LY-13','FL-20','FL-21');
}

export async function checkNoteTall(context) {
  const test=await setup(context,occupancyFixtures[0],occupiedBody(),[2],xml=>xml
    .replace(/(<w:footnote w:id="1"><w:p>)/u,'$1<w:pPr><w:spacing w:before="0" w:after="0" w:line="720" w:lineRule="exact"/></w:pPr>')
    .replace(/ Short note: [^<]+/u,' '+tokens(160)));
  const first=await test.view('tall');
  checkLanding(first,2);
  assert.equal(first.paper[0].body.at(-1).text,'A\nB\n');
  assert.equal(first.paper[1].body[0].text,'Final1');
  assert.ok(first.paper[1].parts[0].height>=48);
  await test.picture('tall-shift',2);
  await test.edit({kind:'word.setParagraphFormat',paragraphId:'word:para:'+pid(6),paragraphFormat:{lineRule:'exact',lineSpacing:12}});
  const fit=await test.view('fit');
  checkLanding(fit,1);
  assert.equal(fit.paper[0].parts[0].height,48);
  await test.picture('tall-fit',1);
  await test.replay('fit',first,fit);
  context.passed('LY-13-tall-line');
}

export async function checkNoteScopes(context) {
  const rows=Array.from({length:8},(_,i)=>para(i,text('Row '+i)+(i?marker(i+2):''),
    [3,7].includes(i)?page:'',i===4?section('continuous'):'' )).join('');
  const test=await setup(context,scopesFixtures[0],rows+section('continuous'),[1,2]);
  const expected={
    continuous:['12/34/56/7','123/45/67/8'],
    eachSect:['12/34/12/3','123/45/12/3'],
    eachPage:['12/12/12/1','123/12/12/1'],
  };
  const check=(state,mode,inserted)=>{
    assert.deepEqual(state.numbering.map(s=>[s.restart,s.start,s.format]),[[mode,1,'decimal'],[mode,1,'decimal']]);
    const pages=state.paper;
    assert.deepEqual(pages.map(p=>p.section),[0,0,1,1].map(n=>'word:section:'+n));
    const labels=key=>pages.map(p=>p[key].map(n=>n.back?.label??n.label).join('')).join('/');
    assert.equal(labels('refs'),expected[mode][Number(inserted)]);
    assert.equal(labels('parts'),labels('refs'));
    const ids=pages.flatMap(p=>p.refs.map(r=>r.id));
    assert.deepEqual(ids.slice(Number(inserted)),[3,4,5,6,7,8,9].map(n=>'footnote:'+n));
    assert.equal(new Set(ids).size,ids.length);
    if(inserted)assert.equal(pages[0].parts[0].text.trim(),'New first note');
  };
  let previous;
  for(const [i,restart] of Object.keys(expected).entries()){
    if(i)await test.edit({kind:'document.batch',commands:[
      {kind:'word.deleteNote',noteType:'footnote',noteId:previous},
      ...(await test.word()).sections.map(s=>({kind:'word.setSectionLayout',sectionId:s.id,
        noteNumbering:{noteType:'footnote',format:'decimal',start:1,position:'pageBottom',restart}})),
    ]});
    const before=await test.view(restart);
    check(before,restart,false);
    await test.edit({kind:'word.insertNote',noteType:'footnote',paragraphId:'word:para:'+pid(0),offset:5,text:'New first note'});
    const after=await test.view(restart+'-inserted');
    check(after,restart,true);
    await test.picture('scope-'+restart,1);
    await test.picture('scope-'+restart+'-section',3);
    const {cold,xml}=await test.replay(restart+'-inserted',before,after);
    previous=cold.paper[0].refs[0].id.split(':')[1];
    assert.equal(Array.from(xml.matchAll(/<w:numRestart w:val="([^"]+)"\/>/gu)).filter(m=>m[1]===restart).length,2);
  }
  context.passed('FL-22');
}

export async function checkNoteContinuation(context) {
  const [name]=occupancyFixtures;
  const lead=para(0,text('Reference')+marker(1))+section('eachSect').replace('<w:numStart w:val="1"/>','<w:numStart w:val="7"/>');
  const test=await setup(context,name,lead,[2],xml=>xml.replace(/ Short note: [^<]+/u,' '+tokens(360)));
  const first=await test.view('before-note');
  const verify=state=>{
    const {paper,notes,numbering}=state;
    assert.deepEqual(numbering.map(n=>[n.restart,n.start]),[['eachSect',7]]);
    assert.ok(paper.length>1);
    assert.equal(paper[0].refs[0].label,'7');
    const fragments=paper.flatMap(p=>p.parts);
    assert.ok(fragments.slice(1).every(part=>part.continued&&!part.back));
    assert.equal(fragments.map(part=>part.text).join(''),notes[0].blocks[0][1]);
    let at=0;
    for(const fragment of fragments){
      assert.equal(fragment.spans[0].offset,at);
      at+=fragment.text.length;
    }
    return fragments.map(n=>n.spans[0].offset);
  };
  const previous=verify(first);
  await test.picture('footnote-prior',2);
  const updated='水尺标定位置会改变下一页续文的起始位置。'.repeat(86)+tokens(365);
  await test.edit({kind:'word.updateNote',...target,text:updated});
  const changed=await test.view('after-note');
  const revised=verify(changed);
  assert.notEqual(previous[1],revised[1]);
  assert.ok(revised.length>previous.length);
  assert.equal(changed.notes[0].text,updated);
  await test.picture('footnote-current',2);
  const {cold}=await test.replay('continued',first,changed);
  assert.deepEqual(verify(cold),revised);
  test.report('note-resume',{name,source:first.source,input:first.prepared,saved:cold.disk,
    build:readFileSync(join(context.tree,'tree-lock.sha256'),'utf8').trim(),previous,revised});
  context.passed('DOCX-07-FL-06');
}
