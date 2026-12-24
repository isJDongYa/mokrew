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
// Section positions and references must be resolved again after moving a subtree.
import assert from 'node:assert/strict';
import {select,setup,xmlPart} from './docx-session-command.mjs';
import {strToU8,strFromU8,unzipSync,zipSync} from 'fflate';
function chapterSeed(input){
  const z=unzipSync(input);const part='word/document.xml',source=strFromU8(z[part]);
  z[part]=strToU8(source.replaceAll('<w:pStyle w:val="Heading1"/>','<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr>')
    .replace('<w:r><w:t>Before making','<w:hyperlink w:anchor="_Toc7351612"><w:r><w:t>Read permit</w:t></w:r></w:hyperlink><w:r><w:t>Before making')
    .replace('<w:r><w:t>Sign the sheet','<w:fldSimple w:instr="REF _Toc7351612"><w:r><w:t>Issue access permit</w:t></w:r></w:fldSimple><w:r><w:t>Sign the sheet'));
  return zipSync(z);
}
const key='chapter-transfer';
const move=(source,target,position)=>({kind:'word.moveChapter',sourceHeadingId:source.id,targetHeadingId:target.id,position});
const geometry=w=>w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout]);
const outline=w=>w.blocks.filter(b=>b.outlineLevel<9).map(b=>[b.text,b.outlineLevel,b.listMarker?.text??null]);
const textOf=(w,id)=>w.blocks.find(b=>b.id===id).text;
const shape=w=>({
  order:w.blocks.map(b=>b.text),outline:outline(w),sections:geometry(w),
  bookmarks:w.bookmarks.map(b=>[b.name,textOf(w,b.startParagraphId),textOf(w,b.endParagraphId)]),
  toc:w.contentsTables.map(t=>[t.instruction,t.paragraphIds.map(id=>textOf(w,id))]),
  ref:w.fields.filter(f=>f.instruction==='REF _Toc7351612').map(f=>f.result),
  link:w.blocks.find(b=>b.text.startsWith('Read permit')).runs[0].href,
});
select(key,'D082','links',(s,w)=>{
  const top=w.blocks[8],peer=w.blocks[13],child=w.blocks[10];
  return {archive:true,command:move(top,peer,'after'),
    invalid:[move(top,child,'before'),move(top,peer,'before'),move(top,top,'after')],
    async read({w,ui,query}){
      const state=shape(w);assert.deepEqual(state,shape(ui));
      for(const p of w.blocks.filter(b=>b.outlineLevel<9||b.text.startsWith('Read permit'))){
        const r=await query('paragraph',{id:p.id});
        assert.equal(r.text,p.text);
        if(p.text.startsWith('Read permit'))assert.equal(r.runs[0].href,state.link);
      }
      const fields=await query('fields');
      assert.deepEqual(fields.items.filter(f=>f.instruction==='REF _Toc7351612').map(f=>f.result),state.ref);
      return state;
    },
    verify(a,b){
      const before=a.value,after=b.value;
      assert.deepEqual(before.outline.slice(0,2),[['Check the tide board',0,'1.'],['Record the reading',1,null]]);
      assert.deepEqual(after.order,[...before.order.slice(0,8),...before.order.slice(13),...before.order.slice(8,13)]);
      assert.deepEqual(after.outline,[['Issue access permit',0,'1.'],['Notify shift supervisor',1,null],['Appendix alarm contacts',2,null],
        ['Check the tide board',0,'2.'],['Record the reading',1,null]]);
      assert.deepEqual(after.sections,before.sections);
      assert.deepEqual(after.bookmarks,[...before.bookmarks].reverse());
      assert.equal(after.link,'#_Toc7351612');assert.deepEqual(after.ref,['Issue access permit']);
      assert.deepEqual(after.bookmarks[0],['_Toc7351612',after.ref[0],after.ref[0]]);
      assert.deepEqual(after.toc,before.toc);
      return after;
    },
    full(ast,value){assert.deepEqual(shape(ast.word),value)},
    inspect(disk){
      const body=xmlPart(disk,'word/document.xml');
      for(const text of ['<w:bookmarkStart w:id="11"','<w:bookmarkStart w:id="12"','w:instr="REF _Toc7351612"','Read permit'])assert.equal(body.split(text).length,2);
      assert.match(body,/Issue access permit[\s\S]*Notify shift supervisor[\s\S]*Check the tide board[\s\S]*Read permit[\s\S]*Record the reading/u);
      return {target:'_Toc7351612',count:1};
    }};
},chapterSeed);

select(key,'D009','boundary',(s,w)=>{
  setup(s,{kind:'word.setParagraphFormat',paragraphId:w.blocks[6].id,paragraphFormat:{outlineLevel:0}});
  const current=s.ast().word;
  const project=w=>({order:w.blocks.map(p=>[p.text,p.type]),sections:geometry(w)});
  const [first,last,next]=[2,6,12].map(i=>current.blocks[i]);
  return {archive:true,command:move(last,first,'before'),invalid:[move(last,next,'before'),move(next,first,'after')],
    async read({w,ui,query}){
      const shape=project(w);assert.deepEqual(shape,project(ui));
      for(const p of w.blocks.filter(p=>p.outlineLevel===0)){
        assert.equal((await query('paragraph',{id:p.id})).text,p.text);
      }
      return shape;
    },
    verify(a,b){
      const x=a.value,y=b.value;
      assert.deepEqual(y.sections,x.sections);assert.equal(y.sections.length,3);
      assert.deepEqual(y.order,[...x.order.slice(0,2),...x.order.slice(6,12),...x.order.slice(2,6),...x.order.slice(12)]);
      return y;
    },
    full(ast,after){assert.deepEqual(project(ast.word),after)}};
});

// The same field set is exposed by section queries and page-number settings.
// Reject unsupported spellings before touching a run, a relation or a story.
for(const clear of [false,true])select(key,'D009',clear?'inherit':'numbered',(s,w)=>{
  const sectionId=w.sections[1].id;
  const patch=values=>({kind:'word.setSectionLayout',sectionId,...values});
  const numbering={pageNumberStart:22,pageNumberFormat:'chineseCounting',pageChapterStyle:3,pageChapterSeparator:'enDash'};
  const keys=Object.keys(numbering);
  if(clear)setup(s,patch(numbering));
  const project=word=>word.sections.map(x=>Object.fromEntries(keys.filter(k=>k in x.pageLayout).map(k=>[k,x.pageLayout[k]])));
  return {archive:true,
    command:patch(clear?Object.fromEntries(keys.map(k=>[k,null])):numbering),
    invalid:[{pageChapterStyle:0},{pageChapterStyle:10},{pageChapterStyle:1.5},{pageChapterStyle:'1'},
      {pageChapterSeparator:'dash'},{pageNumberFormat:'other'},{pageNumberFormat:'decimalFullWidth2'}].map(patch),
    async read({w,ui,query}){
      const values=project(w);assert.deepEqual(values,project(ui));
      const layout=(await query('section',{id:sectionId,limit:1})).section.pageLayout;
      for(const k of keys)assert.equal(layout[k],values[1][k]);
      return values;
    },
    verify(a,b){
      const values=b.value;
      assert.deepEqual(a.value,[{},clear?numbering:{},{}]);
      assert.deepEqual(values,[{},clear?{}:numbering,{}]);
      return values;
    },
    full(ast,after){assert.deepEqual(project(ast.word),after)},
    inspect(bytes){
      const xml=strFromU8(unzipSync(bytes)['word/document.xml']);
      const pg=xml.match(/<w:pgNumType\b[^>]*>/gu)??[];
      assert.equal(pg.length,clear?0:1);
      if(!clear){
        assert.match(pg[0],/w:fmt="chineseCounting"/u);
        assert.match(pg[0],/w:start="22"/u);
        assert.match(pg[0],/w:chapStyle="3"/u);
        assert.match(pg[0],/w:chapSep="enDash"/u);
      }
      return pg;
    },
  };
});
