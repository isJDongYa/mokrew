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
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {digest, clean, body, get, setup, xmlPart, kind, select, missing, open} from '../docx-session-command.mjs';

const main='word/document.xml', foot='word/footnotes.xml', end='word/endnotes.xml';
const note=(n,t='footnote',id='1')=>n[t+'s'].find(v=>v.id===id);
const val=(w,t,id)=>note(w,t,id).blocks.map(p=>p.text);
const ref=(p)=>p.runs?.flatMap(r=>r.noteReference?[r.noteReference]:[])??[];
const anchors=w=>w.blocks.flatMap((p,i)=>ref(p).map(v=>({i,...v})));
const insert=(p,offset,text,noteType='footnote')=>kind('insertNote',{noteType,paragraphId:p.id,offset,text});
const readNotes=async({w,ui,query})=>{
  const index=(await query('stories',{limit:100})).items.filter(x=>x.kind==='footnote'||x.kind==='endnote');
  const notes=[],refs=[];
  for(const story of index){
    const n=note(w,story.kind,story.id.split(':').at(-1));
    assert.equal(n.paragraphId,story.anchorParagraphId);
    assert.equal(n.blocks.length,story.blockCount);
    assert.deepEqual(note(ui,story.kind,n.id).blocks.map(p=>p.text),n.blocks.map(p=>p.text));
    const items=(await query('stories',{id:story.id,limit:30})).items;
    assert.equal(items.length,n.blocks.length);
    items.forEach((v,i)=>assert.ok(n.blocks[i].text.startsWith(v.preview.replace(/…$/u,''))));
    notes.push({story,items:items.map(({preview,length,styleId})=>({preview,length,styleId}))});
  }
  for(const id of new Set(index.map(v=>v.anchorParagraphId))){
    const para=await query('paragraph',{id});
    const objects=para.objects.filter(v=>v.kind==='note');
    assert.deepEqual(objects.map(v=>v.noteReference),ref(get(w,id)));
    for(const o of objects){
      assert.equal(note(w,o.noteReference.noteType,o.noteReference.noteId).paragraphId,id);
      refs.push({id,offset:o.offset,...o.noteReference});
    }
  }
  assert.equal(index.length,refs.length);
  return {notes,refs};
};
const noteCmd=command=>({command,read:readNotes,invalid:[{...command,noteId:'998'}]});
select('WC-134','D011','two-marks',(s,w)=>{
  const p=w.blocks[1];setup(s,insert(p,2,'First note'));
  const command=insert(p,5,'Second note');
  return {command,invalid:[{...command,paragraphId:missing},{...command,offset:p.text.length+1}],read:readNotes,parts:[main,foot],
    verify(a,b){
      assert.deepEqual(body(a.w),body(b.w));
      assert.deepEqual(b.value.refs.map(o=>[o.id,o.offset,o.noteId]),[[p.id,2,'1'],[p.id,5,'2']]);
      assert.deepEqual(b.w.footnotes.map(n=>n.text),['First note','Second note']);
      return b.value;
    }};
});
select('WC-135','D011','cross-runs',(s,w)=>{
  setup(s,insert(w.blocks[1],2,'First note'));
  const fmt=kind('editNoteRange',{noteType:'footnote',noteId:'1',paragraph:0,startOffset:3,endOffset:6,format:{bold:true}});
  setup(s,fmt);
  const command={...fmt,startOffset:2,endOffset:8,text:'New'};delete command.format;
  return {...noteCmd(command),parts:[foot],
    verify(a,b){
      assert.deepEqual(a.value.refs,b.value.refs);
      assert.deepEqual(body(a.w),body(b.w));
      const runs=note(a.w).blocks[0].runs;
      assert.ok(runs.some(r=>r.bold&&r.text==='rst'));
      assert.deepEqual(val(b.w),['\tFNewote']);
      return {before:runs.map(r=>[r.text,!!r.bold]),after:val(b.w),refs:b.value.refs};
    }};
});
select('WC-139','D011','end-to-foot',(s,w)=>{
  setup(s,insert(w.blocks[1],2,'First note'));setup(s,insert(w.blocks[1],6,'End note','endnote'));
  const command=kind('convertEndnoteToFootnote',{noteId:'1'});
  return {...noteCmd(command),parts:[main,foot,end],
    verify(a,b){
      assert.deepEqual(body(a.w),body(b.w));
      assert.deepEqual(val(b.w,'footnote','2'),val(a.w,'endnote','1'));
      assert.deepEqual(val(b.w),val(a.w));
      assert.deepEqual(b.value.refs.map(o=>[o.offset,o.noteType,o.noteId]),[[2,'footnote','1'],[6,'footnote','2']]);
      assert.equal(b.w.endnotes.length,0);return b.value;
    },inspect(bytes){
      assert.doesNotMatch(xmlPart(bytes,main),/<w:endnoteReference\b/);
      assert.match(xmlPart(bytes,foot),/<w:footnote w:id="2"/);
      assert.doesNotMatch(xmlPart(bytes,end),/<w:endnote w:id="1"/);
      return {settingsAndRelationshipsUnchanged:true};
    }};
});
select('WC-140','D083','cross-section',(s,w)=>{
  setup(s,kind('insertSectionBreak',{afterParagraphId:w.blocks[1].id,sectionStart:'nextPage'}));
  const command=kind('convertFootnoteToEndnote',{noteId:'7'});
  return {...noteCmd(command),parts:[main,foot,end,'word/_rels/endnotes.xml.rels'],
    verify(a,b){
      assert.deepEqual(body(a.w),body(b.w));
      assert.equal(a.w.sections.length,b.w.sections.length);assert.ok(b.w.sections.length>=2);
      assert.deepEqual(val(b.w,'endnote','8'),val(a.w,'footnote','7'));
      assert.deepEqual(val(b.w,'endnote','7'),val(a.w,'endnote','7'));
      assert.deepEqual(anchors(b.w),anchors(a.w).map(o=>o.noteType==='footnote'&&o.noteId==='7'?{...o,noteType:'endnote',noteId:'8'}:o));
      assert.equal(note(b.w,'footnote','7'),undefined);
      return {sections:b.w.sections.map(v=>v.startBlockIndex),refs:b.value.refs,body:val(b.w,'endnote','8')};
    },inspect(bytes,seed){
      const ref=xmlPart(seed,'word/_rels/footnotes.xml.rels').match(/Target="(https?:[^"]+)"/)[1];
      assert.ok(xmlPart(bytes,'word/_rels/endnotes.xml.rels').includes(ref));
      assert.match(xmlPart(bytes,end),/<w:hyperlink\b/);
      assert.match(xmlPart(bytes,end),/<w:b\b/);return {copiedTarget:ref};
    }};
});

const readHeaders=async({w,ui,overview,query})=>{
  assert.equal(w.sections.length,overview.items.length);
  const index=(await query('stories',{limit:100})).items.filter(x=>x.kind==='header'||x.kind==='footer');
  const headers=overview.items.map((v,i)=>{
    for(const key of ['headers','footers']){
      const list=ui.sections[i][key];
      assert.equal(v[key].length,list.length);
      v[key].forEach((slot,j)=>{
        const local=list[j];
        assert.equal(slot.partPath,local.partPath);
        assert.equal(slot.inherited,!!local.inherited);
        assert.ok(index.some(st=>st.partPath===slot.partPath&&st.references.some(r=>r.sectionId===v.id&&r.slot===slot.type&&r.inherited===slot.inherited)));
      });
    }
    return {id:v.id,first:v.differentFirstPage,headers:v.headers,footers:v.footers};
  });
  const stories=await Promise.all(index.map(async st=>({...st,blocks:(await query('stories',{id:st.id})).items.map(b=>b.preview)})));
  return {headers,stories};
};
const head=(w,i,type,story='header')=>w.sections[i][story+'s'].find(o=>o.type===type);
const storyOp=command=>({command,read:readHeaders,parts:false,invalid:[{...command,sectionId:'word:section:99'}]});
for(const story of ['header','footer'])for(const type of ['default','first','even']){
  select('WC-130','D033',story+'-'+type,(s,w)=>{
    if(head(w,1,type,story)&&!head(w,1,type,story).inherited)
      setup(s,kind('editPageStory',{sectionId:w.sections[1].id,story,type,action:'link',discardDetached:true}));
    const text='QA '+story+' '+type;
    const command=kind('setHeaderFooter',{sectionId:w.sections[0].id,story,type,text,alignment:'center'});
    const part='word/'+story+(type==='default'?'1':story==='header'?'3':'2')+'.xml';
    const parts=type==='default'?[part]:[part,main,'word/_rels/document.xml.rels','[Content_Types].xml',...(type==='even'?['word/settings.xml']:[])];
    return {...storyOp(command),parts,
      verify(a,b){
        assert.deepEqual(body(a.w),body(b.w));
        const source=head(b.w,0,type,story),inherited=head(b.w,1,type,story);
        assert.ok(inherited.inherited);assert.equal(inherited.partPath,source.partPath);
        const st=b.value.stories.find(o=>o.partPath===source.partPath);
        assert.deepEqual(st.blocks,[text]);assert.equal(st.references.length,2);
        assert.ok(st.references.every(v=>v.sourceSectionId===w.sections[0].id&&v.slot===type));
        for(const other of a.value.stories.filter(o=>o.partPath!==source.partPath))
          assert.deepEqual(b.value.stories.find(o=>o.partPath===other.partPath),other);
        return st;
      }};
  });
}
for(const enabled of [true,false])select('WC-141','D011',enabled?'turn-on':'turn-off',(s,w)=>{
  setup(s,kind('replaceTextAsRevision',{paragraphId:w.blocks[3].id,startOffset:0,endOffset:2,expected:'普通',text:'日常',
    revisionAuthor:'Local editor',revisionDate:'2026-12-13T02:00:00.000Z'}));
  if(!enabled)setup(s,kind('setTrackChanges',{enabled:true}));
  const command=kind('setTrackChanges',{enabled}),p=w.blocks[1];
  return {command,invalid:[{...command,enabled:'false'}],parts:['word/settings.xml'],
    read:async({query,w,ui,overview})=>{
      assert.equal(w.trackChanges,overview.trackChanges);assert.equal(ui.trackChanges,w.trackChanges);
      const revisions=(await query('revisions',{limit:20})).items;
      assert.equal(w.revisions.length,revisions.length);assert.ok(revisions.length);
      return {enabled:w.trackChanges,revisions};
    },verify(a,b){
      assert.equal(a.value.enabled,!enabled);assert.equal(b.value.enabled,enabled);
      assert.deepEqual(a.value.revisions,b.value.revisions);assert.deepEqual(body(a.w),body(b.w));
      return {enabled,ids:b.value.revisions.map(r=>r.id)};
    },inspect(bytes){
      const doc=open('later.docx',bytes);
      try{
        const prior=doc.ast().word.revisions;
        setup(doc,kind('setParagraph',{paragraphId:p.id,runs:[{text:'改写'+p.text.slice(2)}],
          revisionAuthor:'Second',revisionDate:'2026-12-15T00:00:00.000Z'}));
        const reopened=open('later.docx',doc.serialize());
        try{
          const later=reopened.ast().word;
          assert.equal((later.revisions.length>prior.length),enabled);
          for(const r of prior)assert.deepEqual(later.revisions.find(x=>x.id===r.id),r);
          assert.ok(get(later,p.id).text.includes('改写'));
          return {before:prior.length,after:later.revisions.length,ids:later.revisions.map(r=>r.id)};
        }finally{reopened.close()}
      }finally{doc.close()}
    }};
});

select('WC-133','D011','watermark',(s,w)=>{
  const sectionId=w.sections[0].id;
  setup(s,kind('insertSectionBreak',{afterParagraphId:w.blocks[5].id,sectionStart:'nextPage'}));
  for(const type of ['first','default'])
    setup(s,kind('setHeaderFooter',{sectionId,story:'header',type,text:'Shared '+type}));
  const target=s.ast().word.sections[1].id;
  if(!s.ast().word.sections[1].differentFirstPage)setup(s,kind('editPageStory',{action:'firstPage',sectionId:target,enabled:true}));
  const command=kind('setSectionWatermark',{sectionId:target,watermark:'text',text:'MARK',color:'#618172',rotation:-35,opacity:28});
  return {...storyOp(command),parts:[main,'word/_rels/document.xml.rels','[Content_Types].xml','word/header3.xml','word/header4.xml'],verify(a,b){
    assert.deepEqual(body(a.w),body(b.w));
    assert.deepEqual(a.value.headers[0],b.value.headers[0]);
    for(const type of ['default','first']){
      const orig=head(a.w,1,type),src=head(a.w,0,type),item=head(b.w,1,type);
      assert.equal(orig.partPath,src.partPath);
      assert.notEqual(item.partPath,src.partPath);assert.equal(item.watermarks.length,1);
      const summary=b.value.headers[1].headers.find(h=>h.type===type);
      assert.equal(summary.watermarkCount,1);assert.equal(summary.watermarks[0].text,'MARK');
      assert.equal(summary.preview,'Shared '+type);
    }
    return b.value.headers;
  }};
});
select('WC-164','D052','html-import',(s,w)=>{
  const i=w.blocks.findIndex(x=>x.type==='alt-chunk'),chunk=w.blocks[i];
  const command=kind('materializeAltChunk',{altChunkId:chunk.id});
  return {command,invalid:[{...command,altChunkId:'word:alt-chunk:rMissing'}],
    read:async({query,w,ui})=>{
      const items=(await query('body',{limit:100})).items;
      assert.deepEqual(items.map(v=>v.type),w.blocks.map(b=>b.type));
      assert.deepEqual(ui.blocks.map(v=>v.type),w.blocks.map(b=>b.type));
      return items.slice(i,i+3).map(({type,styleId,preview,rowCount,columnCount})=>({type,styleId,preview,rowCount,columnCount}));
    },parts:[main,'word/_rels/document.xml.rels',chunk.partPath],
    verify(a,b){
      assert.equal(a.value[0].type,'alt-chunk');
      assert.ok(!b.w.blocks.some(p=>p.type==='alt-chunk'));
      const [title,p,table]=b.w.blocks.slice(i,i+3);
      assert.equal(title.text,'Release desk supplemental note');
      assert.equal(p.text,'Check by 06:30 and archive the seal.');
      assert.ok(p.runs.find(v=>v.text==='Check by 06:30').bold);
      assert.ok(p.runs.find(v=>v.text==='archive the seal').italic);
      assert.deepEqual(table.rows[0].cells.map(c=>c.blocks[0].text),['Desk','West 2']);
      assert.deepEqual(body(a.w).slice(0,i),body(b.w).slice(0,i));
      assert.deepEqual(body(a.w).slice(i+1),body(b.w).slice(i+3));
      return {items:b.value,runs:p.runs.map(v=>[v.text,!!v.bold,!!v.italic])};
    },inspect(disk){
      assert.ok(!xmlPart(disk,'word/_rels/document.xml.rels').includes(chunk.relationshipId));
      assert.doesNotMatch(xmlPart(disk,main),/<w:altChunk\b/);
      return {removedPart:chunk.partPath,removedRelation:chunk.relationshipId};
    }};
});

select('WC-136','D023','rich-update',(s,w)=>{
  const old=note(w,'footnote','2'),text=old.text.replace('START-OF-LONG-NOTE','REVISED-LONG-NOTE');
  const command=kind('updateNote',{noteType:'footnote',noteId:'2',text});
  return {...noteCmd(command),parts:[foot],
    verify(a,b){
      const current=note(b.w,'footnote','2');
      assert.equal(current.text,text);
      assert.deepEqual(a.value.refs,b.value.refs);
      assert.deepEqual(a.value.notes[0],b.value.notes[0]);
      assert.equal(current.blocks.length,6);
      assert.deepEqual(current.blocks.slice(1),note(a.w,'footnote','2').blocks.slice(1));
      assert.ok(current.blocks[0].runs.some(r=>r.text.includes('REVISED-LONG-NOTE')&&r.bold));
      assert.equal(current.blocks[0].runs[0].storyReferenceMark.kind,'footnote');
      assert.deepEqual(body(a.w),body(b.w));
      return {refs:b.value.refs,text:digest(text),length:text.length,paragraphs:current.blocks.map(p=>[p.text.length,p.runs.length]),
        emphasized:current.blocks[0].runs.filter(r=>r.bold).map(r=>r.text).slice(0,3)};
    }};
});
select('WC-162','D085','restricted-overlap',(s,w)=>{
  const p=w.blocks.find(v=>v.text?.startsWith('Protected text.')),id=p.id;
  const area=(x,y)=>({start:{paragraphId:id,offset:x},end:{paragraphId:id,offset:y}});
  const named=kind('setEditableRange',{range:area(0,8),editor:'Private reviewer'});
  setup(s,named);
  const command=kind('setEditableRange',{range:area(4,12),group:'everyone'});
  return {command,invalid:[{...command,editor:'Invalid'},{...command,group:'Undefined'},{...command,ed:'Unknown'}],
    read:async({w,ui,overview})=>{
      assert.equal(overview.editableRangeCount,w.editableRanges.length);
      assert.deepEqual(clean(ui.editableRanges),clean(w.editableRanges));
      assert.deepEqual(overview.editableRanges,clean(w.editableRanges));
      return overview.editableRanges;
    },verify(a,b){
      assert.deepEqual(body(a.w),body(b.w));
      assert.equal(a.value.length,1);assert.equal(b.value.length,2);
      const named=b.value.find(v=>v.editor),pub=b.value.find(v=>v.group);
      assert.equal(named.editor,'Private reviewer');assert.equal(pub.group,'everyone');
      assert.deepEqual([named.start.offset,named.end.offset,pub.start.offset,pub.end.offset],[0,8,4,12]);
      return {named,pub};
    },inspect(disk){
      const results=[];
      for(const [from,to,allowed] of [[1,3,false],[12,14,false],[3,5,false],[5,7,true],[9,11,true]]){
        const test=open('restricted.docx',disk);
        try{
          setup(test,kind('setDocumentProtection',{protection:{edit:'readOnly',enforcement:true,formatting:false}}));
          const edit=kind('editTextSelection',{paragraphId:id,startOffset:from,endOffset:to,text:'OK'});
          const before=test.ast();
          if(allowed){
            setup(test,edit);assert.equal(get(test.ast().word,id).text.slice(from,to),'OK');
            assert.deepEqual(test.ast().word.editableRanges,before.word.editableRanges);
          }else{
            assert.throws(()=>test.apply(edit),/超出了允许编辑/);assert.equal(test.ast(),before);
          }
          results.push({from,to,allowed});
        }finally{test.close()}
      }
      return results;
    }};
});

// D108 already supplies a PAGE field and a second section linked to the first.
// Keep the original file intact. Seed an adjacent paragraph with a drawing and
// a local bookmark link in another copy to exercise preservation of both.
function withHeaderDetail(bytes){
  const entries=unzipSync(bytes);
  const xml=strFromU8(entries[hdr]);
  const second='<w:p><w:bookmarkStart w:id="8" w:name="ShiftRecord"/><w:r><w:t>Record</w:t></w:r>'+
    '<w:bookmarkEnd w:id="8"/><w:hyperlink w:anchor="ShiftRecord"><w:r><w:t>Jump to record</w:t></w:r></w:hyperlink>'+
    '<w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="ShiftSquare" style="width:30pt;height:20pt" fillcolor="#2B6590"/></w:pict></w:r></w:p>';
  entries[hdr]=strToU8(xml.replace('</w:hdr>',second+'</w:hdr>'));
  return zipSync(entries);
}
const hdr='word/header3.xml';
for(const extra of [false,true])select('WC-132','D108',extra?'graphic-link':'original',(s,w)=>{
  const command=kind('editPageStory',{sectionId:w.sections[0].id,story:'header',type:'default',action:'editRange',paragraph:0,
    startOffset:0,endOffset:5,text:'North'});
  return {...storyOp(command),parts:[hdr],verify(a,b){
    assert.deepEqual(body(a.w),body(b.w));
    const before=a.value.stories.find(o=>o.partPath===hdr),after=b.value.stories.find(o=>o.partPath===hdr);
    assert.deepEqual(after.references,before.references);
    assert.ok(after.references.some(v=>v.inherited));
    assert.deepEqual(after.blocks,before.blocks.map((v,i)=>i?v:v.replace('Tidal','North')));
    assert.ok(after.blocks[0].includes('North intake'));
    return after;
  },inspect(disk,bytes){
    const before=xmlPart(bytes,hdr),after=xmlPart(disk,hdr);
    const field=before.match(/<w:fldSimple\b.+?<\/w:fldSimple>/)[0];
    assert.ok(after.includes(field));
    if(extra){
      for(const rx of [/<w:hyperlink\b.+?<\/w:hyperlink>/,/<w:pict>.+?<\/w:pict>/]){
        assert.ok(after.includes(before.match(rx)[0]));
      }
    }
    return {field,adjacentControls:extra};
  }};
},extra?withHeaderDetail:undefined);
