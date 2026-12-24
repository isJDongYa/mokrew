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
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const fixtures=[
  'docx-04-multilingual-formatting.docx',
  'docx-10-section-columns-and-breaks.docx',
  'docx-17-paragraph-surfaces-and-tabs.docx',
  'docx-35-intake-operation-ledger.docx',
  'docx-73-south-reach-theme-schemes.docx',
  'docx-83-native-cover-gallery.docx',
];
const [mixed,columns,paragraphs,ledger,themed,covers]=fixtures;
const page='.document-body .office-page[data-document-page]';
const clean=x=>JSON.parse(JSON.stringify(x));
const shape=w=>clean({
  blocks:w.blocks.map(b=>[b.text,b.styleId,b.runs?.map(r=>[r.text,r.color,r.break,r.lastRenderedPageBreak]),
    b.paragraphFormat?.dropCap]),sections:w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout]),
});
const sel=p=>page+' p[data-paragraph="'+p.id+'"]';
async function start(c,name,key){
  const context={...c,passed:(...ids)=>c.passed(...ids.map(id=>id.replace(/^UI-/u,'')))};
  const d=await layoutRibbonScenario(context,key,name,shape);
  const read=(fn,...args)=>c.evaluate('('+fn+')('+args.map(o=>JSON.stringify(o)).join(',')+')');
  const update=async(label,command)=>{
    const before=await d.status(),id=await c.activeDocument();
    const {after,paper}=await d.edit(label,async()=>{
      let result=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_edit',input:{id,revision:before.revision,command}});
      if(result.detailResource)result=JSON.parse(c.host.runtime.resources.bytes(result.detailResource).toString());
      assert.ok(result.ok,result.text);
      const receipt=JSON.parse(result.text);assert.equal(receipt.change.origin,'agent');
      d.note(label+'-agent',{command,base:before.revision,changed:receipt.change.changedParts});
    });
    assert.deepEqual(shape(await d.word()),shape(after));return {after,paper};
  };
  const show=async(key,s=page)=>{
    await read(s=>{const n=document.querySelector(s);n?.scrollIntoView({block:'center'});return !!n},s);
    await d.idle();await c.shot(dkey+'-'+key);
  };
  const dkey=key;
  return {...d,update,read,show};
}
export async function pwHints(c){
  const d=await start(c,mixed,'pw-hints'),p=d.original.blocks[1];
  const positions=async()=>d.read(s=>[...document.querySelectorAll(s)].map(node=>{
    const b=node.getBoundingClientRect();
    return [node.dataset.pageLabel,[...node.querySelectorAll('p[data-paragraph]')].map(p=>{
      const r=p.getBoundingClientRect();return [p.dataset.paragraph,p.textContent,Math.round(r.top-b.top),Math.round(r.left-b.left)];
    })];
  }),page);
  const initial=await positions();
  // A split run can change a glyph's subpixel advance. Check page membership and
  // original text exactly, and compare rounded coordinates within one CSS pixel.
  const compare=actual=>{
    assert.equal(actual.length,initial.length);
    actual.forEach(([label,rows],i)=>{
      assert.equal(label,initial[i][0]);assert.equal(rows.length,initial[i][1].length);
      rows.forEach(([id,text,y,x],j)=>{
        const [key,value,top,left]=initial[i][1][j];
        assert.equal(key,id);assert.equal(value,text);assert.ok(Math.abs(top-y)<=1);assert.ok(Math.abs(left-x)<=1);
      });
    });
  };
  const {after}=await d.update('marker',{kind:'word.setLastRenderedPageBreaks',breaks:[{paragraphId:p.id,offset:3}]});
  assert.ok(after.blocks[1].runs.some(r=>r.lastRenderedPageBreak));compare(await positions());
  await d.cold('hints');const cold=await positions();
  d.note('same-page',{initial,cold});compare(cold);d.finish('WC-042');
}
export async function pwColumns(c){
  const d=await start(c,paragraphs,'pw-columns');
  await d.update('two',{kind:'word.setSectionLayout',sectionId:'word:section:0',columns:{count:2,spacing:34,separator:false}});
  const [first,second]=d.original.blocks;
  const coords=async()=>d.read((a,b)=>[a,b].map(s=>[...document.querySelectorAll(s)].filter(p=>p.textContent.trim()).map(p=>{
    const column=p.closest('.word-column'),page=p.closest('[data-document-page]');
    return {page:+page.dataset.documentPage,col:[...page.querySelectorAll('.word-column')].indexOf(column),
      text:p.textContent,x:p.offsetLeft,y:p.offsetTop};
  })),sel(first),sel(second));
  const before=await coords();assert.equal(before[0][0].col,before[1][0].col);
  await d.update('split',{kind:'word.setParagraphColumnBreak',paragraphId:second.id,edge:'before',enabled:true});
  const after=await coords();d.note('columns',{before,after});assert.equal(after[1][0].col,1);
  await d.history('撤销');await d.idle();assert.deepEqual(await coords(),before);
  await d.history('重做');await d.idle();assert.deepEqual(await coords(),after);
  await d.cold('split');const cold=await coords();d.note('reopened',{cold});assert.equal(cold[1][0].col,1);d.finish('WC-035');
}
export async function pwOdd(c){
  const d=await start(c,columns,'pw-odd');
  const {after,paper}=await d.update('odd',{kind:'word.insertSectionBreak',afterParagraphId:d.original.blocks[5].id,sectionStart:'oddPage'});
  const target=after.sections[2],p=paper.find(p=>p.section===target.id&&!p.blank);
  d.note('landing',{paper,target:target.id,headers:target.headers.map(h=>[h.partPath,h.inherited])});
  assert.equal(p.n%2,1);assert.ok(paper[p.n-2].blank);
  assert.ok(target.headers.every(h=>h.inherited));assert.ok(p.header);
  await d.show('parity',page+'[data-document-page="'+(p.n-1)+'"]');
  const {paper:cold}=await d.cold('odd');assert.equal(cold[p.n-1].header,p.header);
  assert.ok(cold[p.n-2].blank);d.finish('WC-036');
}
export async function pwCover(c){
  const d=await start(c,covers,'pw-cover');
  await d.update('start',{kind:'word.setSectionLayout',sectionId:'word:section:0',pageNumberStart:17});
  const {paper,after}=await d.update('cover',{kind:'word.insertCoverPage',entryId:d.original.glossary[0].id});
  d.note('numbering',{paper});assert.equal(paper[0].label,'17');assert.equal(after.sections[0].pageLayout.pageNumberStart,17);
  assert.equal(paper[0].sample[0],'OPERATIONS HANDBOOK');assert.equal(paper[1].label,'18');assert.equal(paper[1].sample.find(Boolean),d.original.blocks[0].text.slice(0,32));
  await d.show('body',page+'[data-document-page="2"]');
  const {paper:cold}=await d.cold('cover');assert.deepEqual(cold.map(p=>[p.label,p.sample]),paper.map(p=>[p.label,p.sample]));
  d.finish('WC-043');
}


export async function pwInitials(c){
  const d=await start(c,mixed,'pw-initials'),p=d.original.blocks[1];
  const text='E\u0301tude '+'from the waterfront and fleet registry authority. '.repeat(12);
  await d.update('compose',{kind:'word.setParagraph',paragraphId:p.id,runs:[{text}]});
  const {after}=await d.update('drop',{kind:'word.addDropCap',paragraphId:p.id,variant:'drop',lines:3,spacing:6});
  assert.equal(after.blocks[1].text+after.blocks[2].text,text);
  const lines=async()=>d.read(s=>{
    const p=document.querySelector(s),cap=p.querySelector('.word-drop-cap'),r=cap.getBoundingClientRect();
    const frame=p.closest('.office-page'),pt=x=>Math.round(x*.75*frame.offsetWidth/frame.getBoundingClientRect().width*100)/100;
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),range=new Range(),starts=[];
    for(let t=walker.nextNode();t&&starts.length<6;t=walker.nextNode()){
      if(cap.contains(t))continue;
      for(let i=0;i<t.length&&starts.length<6;i++){
        if(!t.data[i].trim())continue;
        range.setStart(t,i);range.setEnd(t,i+1);
        const a=range.getBoundingClientRect();
        if(a.width>0&&(!starts.length||Math.abs(pt(a.top-r.top)-starts.at(-1).top)>1)){
          starts.push({top:pt(a.top-r.top),left:pt(a.left-r.right),char:t.data[i]});
        }
      }
    }
    return {text:cap.textContent,starts,height:pt(r.height),width:pt(r.width),gap:parseFloat(getComputedStyle(cap).marginRight)*.75};
  },sel(p));
  const actual=await lines();d.note('drop-wrap',actual);
  assert.equal(actual.text,'E\u0301');assert.equal(actual.starts.length,6);assert.equal(actual.gap,6);
  actual.starts.forEach(({left},i)=>assert.ok(i<3?Math.abs(left-6)<.3:left<0));
  await d.cold('drop');assert.deepEqual(await lines(),actual);d.finish('WC-029');
}
export async function pwTheme(c){
  const d=await start(c,themed,'pw-theme'),targets=[0,5,6].map(i=>sel(d.original.blocks[i]));
  const colors=async()=>d.read(selectors=>selectors.map(s=>{
    const p=document.querySelector(s);
    return getComputedStyle(p.querySelector('.word-run')).color;
  }),targets);
  const before=await colors();
  const {after}=await d.update('accent',{kind:'word.setDocumentTheme',colors:{accent1:'#266847'}});
  const actual=await colors();d.note('theme-references',{before,actual});
  assert.deepEqual(actual,[0,5,6].map(i=>'rgb('+after.blocks[i].runs[0].color.slice(1).match(/../gu).map(h=>parseInt(h,16)).join(', ')+')'));
  assert.notEqual(before[0],actual[0]);assert.notEqual(before[1],actual[1]);assert.equal(before[2],actual[2]);
  await d.cold('theme');assert.deepEqual(await colors(),actual);d.finish('WC-027');
}

export async function pwLines(c){
  const d=await start(c,ledger,'pw-lines');
  const marks=()=>d.read(s=>[...document.querySelectorAll(s)].map(p=>({n:+p.dataset.documentPage,section:p.dataset.wordSection,
    lines:[...p.querySelectorAll('[data-word-line-number]')].map(m=>+m.dataset.wordLineNumber)})),page);
  const command=(i,restart,start,countBy=1)=>({kind:'word.setSectionLineNumbers',sectionId:d.original.sections[i].id,
    numbering:restart?{start,countBy,distance:12,restart}:null});
  await d.update('prefix',command(0,'continuous',101));
  const initial=await marks(),prefix=initial.filter(o=>o.section===d.original.sections[0].id);
  assert.equal(prefix[0].lines[0],101);assert.ok(prefix.at(-1).lines.length);
  let last;
  for(const [how,restart,interval] of [['page','newPage',1],['section','newSection',1],['off',null,1],['continue','continuous',1],['sparse','newPage',2]]){
    await d.update(how,command(1,restart,9,interval));
    const current=await marks(),sections=current.slice(prefix.length);
    d.note(how+'-marks',{current});assert.deepEqual(current.slice(0,prefix.length),prefix);
    assert.ok(sections.length>=2);let next=restart==='continuous'?prefix.at(-1).lines.at(-1)+1:9;
    for(const {lines} of sections){
      if(!restart){assert.deepEqual(lines,[]);continue}
      if(restart==='newPage')next=9;
      assert.ok(lines.length);for(const value of lines){
        if(next%interval)next++;
        assert.equal(value,next);next+=interval;
      }
    }
    await d.show(how+'-target',page+'[data-document-page="'+sections[0].n+'"]');last=current;
  }
  await d.cold('lines');assert.deepEqual(await marks(),last);d.finish('WC-039');
}
export async function pwBorders(c){
  const d=await start(c,ledger,'pw-borders'),section=d.original.sections[0],sides=['left','right','top','bottom'];
  const edges=Object.fromEntries(sides.map((k,i)=>[k,{style:'single',size:1,space:8+i,color:'#336699'}]));
  const measure=()=>d.read(s=>[...document.querySelectorAll(s)].map(p=>{
    const frame=p.getBoundingClientRect(),border=p.querySelector('.word-page-border');
    if(!border)return null;
    const r=border.getBoundingClientRect(),rate=p.offsetWidth/frame.width*.75;
    const story=tag=>{
      const m=p.querySelector(tag+'.word-page-story:not([data-empty])');
      return m?.childElementCount?parseFloat(m.style[tag==='header'?'top':'bottom'])*.75:null;
    };
    return {mode:border.dataset.wordPageBorder,
      insets:[r.left-frame.left,frame.right-r.right,r.top-frame.top,frame.bottom-r.bottom].map(n=>Math.round(n*rate*100)/100),
      header:story('header'),footer:story('footer')};
  }),page+'[data-word-section="'+section.id+'"]');
  let last;
  for(const [offsetFrom,display] of [['page','firstPage'],['text','notFirstPage']]){
    await d.update(offsetFrom,{kind:'word.setSectionPageBorders',sectionId:section.id,borders:{display,offsetFrom,zOrder:'front',edges}});
    last=await measure();d.note(offsetFrom+'-measurement',{frames:last});assert.ok(last.length>=2);
    last.forEach((frame,i)=>{
      if((i===0)!==(display==='firstPage')){assert.equal(frame,null);return}
      assert.equal(frame.mode,offsetFrom);
      sides.forEach((side,j)=>{
        const bound=Math.min(section.pageLayout.margins[side],(j===2?frame.header:j===3?frame.footer:null)??Infinity);
        const expected=offsetFrom==='page'?8+j:bound-8-j-1;
        assert.ok(Math.abs(expected-frame.insets[j])<1,[side,expected,frame.insets[j]].join(' '));
      });
    });
    await d.show(offsetFrom+'-target',page+'[data-document-page="'+(offsetFrom==='page'?1:2)+'"]');
  }
  await d.cold('borders');assert.deepEqual(await measure(),last);d.finish('WC-040');
}

export async function pwSymbols(c){
  const d=await start(c,mixed,'pw-symbols'),p=d.original.blocks[1];
  const operations=[['insert',0x1d6c2,'Cambria Math'],['update',0x1d11e,'Noto Music'],['delete']];
  for(const [action,codePoint,fontFamily] of operations){
    const glyph=codePoint?String.fromCodePoint(codePoint):'';
    const text=p.text.slice(0,1)+glyph+p.text.slice(1);
    const op={kind:'word.'+action+'Symbol',paragraphId:p.id,offset:1,...(codePoint?{codePoint,fontFamily}:{})};
    const {after}=await d.update(action,op);assert.equal(after.blocks[1].text,text);
    const cold=await d.cold(action,!!codePoint);
    const crop=await d.read((s,glyph)=>{
      const paragraph=document.querySelector(s);
      const element=[...paragraph.querySelectorAll('[data-word-declared-font]')].find(el=>glyph&&el.textContent===glyph);
      return {text:paragraph.textContent,family:element?.dataset.wordDeclaredFont,advance:element?.getBoundingClientRect().width};
    },sel(p),glyph);
    const markers=[...cold.xml.matchAll(/mkid:symbol="([A-F0-9]+)"/gu)].map(m=>m[1]);
    d.note(action+'-identity',{markers,crop});
    assert.equal(crop.text,text);assert.equal(crop.family,fontFamily);
    if(codePoint)assert.ok(crop.advance>0);
    assert.deepEqual(markers,codePoint?[codePoint.toString(16).toUpperCase()]:[]);
    assert.deepEqual(cold.w.blocks[1].runs.filter(r=>r.symbol).map(r=>r.symbol.codePoint),codePoint?[codePoint]:[]);
  }
  d.finish('ED-10');
}
