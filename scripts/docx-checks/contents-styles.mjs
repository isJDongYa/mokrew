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
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {select,clean,setup} from '../docx-session-command.mjs';
import {styleCopy,entries,inspectStyle} from '../docx-contents-style-copy.mjs';

function pagination(w){
  let page=1;
  const paragraphs={};
  for(const p of w.blocks){
    if(p.type!=='paragraph')continue;
    paragraphs[p.id]={label:String(page),section:1,physical:page,sectionPages:3};
    if(p.runs.some(r=>r.break?.kind==='page'))page++;
  }
  for(const p of Object.values(paragraphs))p.sectionPages=page;
  return {count:page,paragraphs};
}
const view=w=>(w.contentsTables??[]).map(t=>({
  id:t.id,entries:entries(w,t).map(p=>({text:p.text,style:p.styleId,
    lines:p.runs.filter(r=>r.text).map(r=>[r.text,r.href,r.bold,r.italic,r.color,r.underline]),
    tabs:p.paragraphFormat.tabStops})),
}));
const read=async({w,ui,overview})=>{
  const index=view(w);
  assert.deepEqual(view(ui),index);
  assert.deepEqual(overview.contents?.items.map(t=>t.id)??[],index.map(t=>t.id));
  return clean(index);
};
const verifyEntries=(w,expected)=>{
  const rows=entries(w);
  assert.deepEqual(rows.map(p=>p.text),expected);
  for(const row of rows){
    const link=row.runs.find(r=>r.href)?.href;
    assert.ok(link?.startsWith('#_Toc'));
    assert.ok(w.bookmarks.find(b=>b.name===link.slice(1)));
    const tab=row.paragraphFormat.tabStops.at(-1);
    assert.equal(tab.alignment,'right');assert.equal(tab.leader,'dot');
  }
};
const key='contents-formats';
for(const [doc,depth,expected] of [
  ['D083',1,['Cabinet position\t1']],
  ['D082',3,['Check the tide board\t2','Record the reading\t2','Issue access permit\t3','Notify shift supervisor\t3','Appendix alarm contacts\t3']],
]){
  select(key,doc,'insert-'+doc,(_,w)=>{
    const command={kind:'word.insertHeadingContents',depth,pagination:pagination(w),afterParagraphId:w.blocks[1].id};
    return {read,command,archive:true,invalid:[{...command,depth:0},{...command,depth:10},{...command,pagination:undefined}],
      verify(a,b){
        assert.equal(b.value.length,a.value.length+1);
        verifyEntries(b.w,expected);
        assert.equal(b.w.contentsTables[0].startParagraphId,b.w.blocks[2].id);
        assert.deepEqual(b.value.slice(1),a.value);
        for(const p of entries(b.w)){
          const start=b.w.bookmarks.find(b=>b.name===p.runs.find(r=>r.href).href.slice(1)).startParagraphId;
          const source=b.w.blocks.find(p=>p.id===start);
          assert.equal(source.text,p.text.split('\t')[0]);assert.equal(p.styleId,'TOC'+(1+source.outlineLevel));
        }
        return {expected,depth};
      },
    };
  });
}
for(const [scope,expected] of [
  ['pages',['Tide board instructions (old)\t2','Issue obsolete permit\t3']],
  ['all',['Check the tide board\t2','Record the reading\t2','Issue access permit\t3','Notify shift supervisor\t3']],
]){
  select(key,'D082','style-'+scope,(_,w)=>{
    const command={kind:'word.updateHeadingContents',scope,tableId:w.contentsTables[0].id,pagination:pagination(w)};
    return {read,command,archive:true,invalid:[{...command,tableId:'other'},{...command,scope:'unspecified'}],
      verify(a,b){
        verifyEntries(b.w,expected);
        assert.equal(a.value[0].id,b.value[0].id);
        const first=entries(b.w)[0].runs;
        const text=first.find(r=>r.text?.includes(scope==='pages'?'Tide':'Check'));
        assert.ok(text.bold);assert.ok(first.find(r=>r.text==='2').italic);
        return {expected,scope};
      },
      inspect:bytes=>inspectStyle(bytes,scope),
    };
  },styleCopy);
}

const extend=bytes=>{
  const parts=unzipSync(bytes);
  const xml=strFromU8(parts['word/document.xml'])
    .replace('TOC \\o "1-2" \\h','TOC \\o "1-2" \\n "2-2" \\h')
    .replace('<w:p><w:r><w:t>Placement for new contents','<w:p><w:pPr><w:pStyle w:val="HarborNotice"/></w:pPr><w:r><w:t>Placement for new contents')
    .replace('<w:t>Record the reading</w:t></w:r>','<w:t>Record the reading</w:t></w:r><w:fldSimple w:instr="TC &quot;Observation mark&quot; \\f C \\l 2"/>')
    .replace('<w:t>Notify shift supervisor</w:t></w:r>','<w:t>Notify shift supervisor</w:t></w:r><w:fldSimple w:instr="TC &quot;Shift report&quot; \\f C \\l 3 \\n"/>');
  const styles=strFromU8(parts['word/styles.xml']).replace('</w:styles>','<w:style w:type="paragraph" w:customStyle="1" w:styleId="HarborNotice"><w:name w:val="Notice Example"/></w:style></w:styles>');
  assert.match(xml,/HarborNotice.*Observation mark.*Shift report/u);
  parts['word/document.xml']=strToU8(xml);parts['word/styles.xml']=strToU8(styles);
  return Buffer.from(zipSync(parts,{level:2,mtime:new Date(2026,0,1)}));
};
for(const [label,options,expected] of [
  ['marked',{entryId:'C'},[['Observation mark\t2',2],['Shift report',3]]],
  ['style-map',{styles:[{styleId:'HarborNotice',level:4}]},[['Placement for new contents\t1',4],
    ['Check the tide board\t2',1],['Record the reading\t2',2],['Issue access permit\t3',1],['Notify shift supervisor\t3',2]]],
  ['omit-range',null,[['Check the tide board\t2',1],['Record the reading',2],['Issue access permit\t3',1],['Notify shift supervisor',2]]],
  ['structure',null,[['Check the tide board\t2',1],['Notify shift supervisor',2],['New tide summary',2],['Issue access permit\t3',1]]],
]){
  select(key,'D082',label,s=>{
    if(label==='structure'){
      const locate=text=>s.ast().word.blocks.find(b=>b.text===text).id;
      setup(s,{kind:'word.deleteParagraph',paragraphId:locate('Record the reading')});
      setup(s,{kind:'word.insertParagraph',afterParagraphId:locate('Check the tide board'),text:'New tide summary',styleId:'Heading2'});
      setup(s,{kind:'word.moveParagraphs',paragraphIds:[locate('Notify shift supervisor')],targetParagraphId:locate('New tide summary'),position:'before'});
    }
    const w=s.ast().word;
    const command={kind:'word.updateHeadingContents',tableId:w.contentsTables[0].id,scope:'all',pagination:pagination(w),
      ...(options?{depth:2,contentsOptions:{...options,hyperlinks:true,pages:true}}:{})};
    return {read,command,archive:true,invalid:[{...command,contentsOptions:{entryId:'AB'}},{...command,contentsOptions:{styles:[{styleId:'NoStyle',level:3}]}}],
      verify(a,b){
        const current=entries(b.w);assert.deepEqual(current.map(p=>[p.text,Number(p.styleId.slice(3))]),expected);
        for(const [i,p] of current.entries()){
          const mark=p.runs.find(r=>r.href).href.slice(1);
          const target=b.w.bookmarks.find(m=>m.name===mark).startParagraphId;
          const head=b.w.blocks.find(z=>z.id===target);
          assert.equal(head.text,label==='marked'?['Record the reading','Notify shift supervisor'][i]:p.text.split('\t')[0]);
          const ref=b.w.fields.filter(f=>f.paragraphId===p.id&&f.instruction.startsWith('PAGEREF '));
          assert.equal(ref.length,p.text.includes('\t')?1:0);
        }
        return {label,expected};
      },
    };
  },extend);
}
