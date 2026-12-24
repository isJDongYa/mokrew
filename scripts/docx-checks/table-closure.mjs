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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { tableRoundTrip } from '../docx-table-roundtrip.mjs';

const {next,trial,denied,finish,apply,table,word,cell,main,hash}=await tableRoundTrip('table-closure','TB-02',[
  ['D031','docx-20-reservoir-table-register.docx','95e667bf59c5'],
  ['D067','docx-43-east-canal-shift-register.docx','9d0919499897'],
  ['D133','docx-86-empty-paper.docx','a4bedf390d7d'],
]);
const nested=t=>cell(t,3,1).blocks.find(b=>b.type==='table');
const texts=t=>t.rows.map(r=>r.cells.map(c=>c.blocks.filter(b=>b.type==='paragraph').map(p=>p.text)));
const row=(t,index)=>({tableId:t.id,rowId:t.rows[index].id});
const rowAdd=(t,index,position='after')=>({kind:'word.insertTableRow',tableId:t.id,referenceRowId:t.rows[index].id,position});
const rowDel=(t,index)=>({kind:'word.deleteTableRow',...row(t,index)});
const colAdd=(t,r,c,gridOffset=0)=>({kind:'word.insertTableColumn',tableId:t.id,referenceCellId:cell(t,r,c).id,gridOffset});
const colDel=(t,r,c)=>({kind:'word.deleteTableColumn',tableId:t.id,cellId:cell(t,r,c).id});
const rows=(s,from,to,last=1)=>{
  const t=table(s), cellIds=t.rows.slice(from,to+1).flatMap(r=>r.cells.slice(0,last+1)).map(c=>c.id);
  apply(s,{kind:'word.mergeTableCells',tableId:t.id,cellIds,startCellId:cellIds[0],endCellId:cellIds.at(-1)});
};
{
  const s=next('D133'), first=word(s).blocks[0].id;
  apply(s,{kind:'word.insertTable',rows:2,columns:2,afterParagraphId:first});
  const outer=table(s),anchor=cell(outer,0,0).blocks[0].id;
  const verify=doc=>{
    const t=table(doc),b=cell(t,0,0).blocks;
    assert.deepEqual(t.columnWidths,outer.columnWidths);
    assert.equal(t.id,outer.id);
    assert.equal(b[0].id,anchor);
    assert.deepEqual(b.map(p=>p.type),['paragraph','table','paragraph']);
    assert.equal(b[1].rows.length,2);
    assert.deepEqual(b[1].columnWidths,[38,38,38]);
    assert.equal(b[2].text,'');
    return {outer:t.id,inner:b[1].id,first:b[0].id,last:b.at(-1).id};
  };
  await trial(s,'D133','nested-create',{kind:'word.insertTable',afterParagraphId:anchor,rows:2,columns:3,
    tableSizing:'fixed',columnWidth:38},verify,['TB-02','WC-044']);
  s.close();
}
for(const [key,start,c,offset] of [['head',0,0,0],['tail',4,3,1]]) {
  const s=next('D031'),t=table(s),original=texts(t),within=texts(nested(t));
  const properties=t.rows.map(r=>[r.directRowProperties,r.rowExceptionProperties]);
  const names=t.rows.map(r=>r.cells.map(c=>c.id));
  const verify=doc=>{
    const now=table(doc);
    assert.deepEqual(now.rows.map(r=>[r.directRowProperties,r.rowExceptionProperties]),properties);
    const r=now.rows[1];
    const extra=now.columnWidths.length-4;
    assert.equal(r.gridBefore,1+(start===0?extra:0));
    assert.equal(r.gridAfter,1+(start===4?extra:0));
    assert.equal(r.widthBefore?.value,90*(1+(start===0?extra:0)));
    assert.equal(r.widthAfter?.value,115*(1+(start===4?extra:0)));
    const inner=now.rows[3].cells.flatMap(z=>z.blocks).find(b=>b.type==='table');
    assert.deepEqual(texts(inner),within);
    assert.equal(inner.id,nested(t).id);
    if(!extra){
      assert.deepEqual(texts(now),original);
      assert.deepEqual(now.rows.map(r=>r.cells.map(c=>c.id)),names);
    }
    return {grid:now.columnWidths,widthBefore:r.widthBefore.value,widthAfter:r.widthAfter.value,inner:inner.id};
  };
  await trial(s,'D031','omitted-'+key+'-insert',colAdd(t,0,c,offset),verify);
  await trial(s,'D031','omitted-'+key+'-delete',colDel(table(s),0,start),verify);
  s.close();
}
{
  const s=next('D031'),t=table(s);
  const sparse=r=>[r.id,r.gridBefore,r.gridAfter,r.widthBefore,r.widthAfter,r.directRowProperties,
    r.cells.map(c=>[c.id,c.gridColumnIndex,c.directCellProperties])];
  const sourceShape=t.rows.map(sparse);
  const check=added=>doc=>{
    const now=table(doc);
    assert.deepEqual(now.columnWidths,t.columnWidths);
    const saved=now.rows.filter((_,i)=>!added||i!==2);
    assert.deepEqual(saved.map(sparse),sourceShape);
    if(added){
      const next=now.rows[2];
      assert.equal(next.cells.length,4);
      assert.deepEqual(next.cells.map(c=>c.width.value),t.columnWidths);
      assert.ok(next.cells.every(c=>c.blocks.length===1&&c.blocks[0].text===''));
    }else assert.deepEqual(texts(now),texts(t));
    return {grid:now.columnWidths,originalRows:saved.map(r=>r.id),newRow:added?now.rows[2].id:null};
  };
  await trial(s,'D031','omitted-row-insert',rowAdd(t,1),check(true));
  await trial(s,'D031','omitted-row-delete',rowDel(table(s),2),check(false));
  s.close();
}
for(const axis of ['row','column']) {
  const s=next('D031'),outer=table(s),t=nested(outer),original=texts(t);
  const verify=doc=>{
    const now=table(doc),inner=nested(now);
    assert.equal(inner.id,t.id);
    assert.deepEqual(texts(now),texts(outer));
    assert.deepEqual(now.columnWidths,outer.columnWidths);
    assert.deepEqual(cell(now,3,1).blocks.map(b=>b.type),['paragraph','table','paragraph']);
    return {outer:now.id,inner:inner.id,innerTextSha256:hash(JSON.stringify(texts(inner)))};
  };
  await trial(s,'D031','nested-'+axis+'-insert',axis==='row'?rowAdd(t,0):colAdd(t,0,0,1),verify);
  const nextTable=nested(table(s));
  assert.deepEqual([nextTable.rows.length,nextTable.columnWidths.length],axis==='row'?[3,2]:[2,3]);
  await trial(s,'D031','nested-'+axis+'-delete',axis==='row'?rowDel(nextTable,1):colDel(nextTable,0,1),verify);
  assert.deepEqual(texts(nested(table(s))),original);
  s.close();
}
const date='2026-12-16T00:00:00Z',author='Reviewer';
const mark=(p,q=p)=>({startParagraphId:p.id,startOffset:0,endParagraphId:q.id,endOffset:4});
const comment=range=>({kind:'word.addComment',...range,author,date,text:'Review'});
const bookmark=range=>({kind:'word.insertBookmark',...range,name:'Across'});
const page=p=>({kind:'word.insertField',paragraphId:p.id,offset:p.text.length,representation:'complex',instruction:'PAGE',result:'1'});
const styles={verticalAlign:'bottom',margins:{left:7},borders:{
  left:{style:'single',size:1.5,color:'#336699'},right:{style:'double',size:2,color:'#228844'},
}};
const rowStyle={height:23,heightRule:'exact',cantSplit:true};
const appearance=c=>{
  const {verticalAlign,margins,borders}=c.directCellProperties;
  const value={verticalAlign,margins,borders};
  assert.deepEqual(value,styles);
  return value;
};
function head(t,src){
  assert.deepEqual(t.rows.filter(r=>r.repeatHeader).map(r=>r.id),[src.rows[0].id]);
  assert.deepEqual(t.rows[0].directRowProperties,src.rows[0].directRowProperties);
  assert.deepEqual(texts(t)[0],texts(src)[0]);
  return t.rows[0].id;
}
{
  const s=next('D067'),t=table(s),p=cell(t,1,0).blocks[0],q=cell(t,4,2).blocks[0],a=mark(p,q);
  apply(s,bookmark(a));
  apply(s,comment(a));
  apply(s,page(p));
  rows(s,1,3);
  apply(s,{kind:'word.setTableRowProperties',...row(t,1),properties:rowStyle});
  apply(s,{kind:'word.setTableCellProperties',tableId:t.id,cellId:cell(t,1,0).id,properties:styles});
  const contents=texts(table(s))[1][0].filter(Boolean);
  const check=count=>doc=>{
    const now=table(doc),master=cell(now,1,0),b=word(doc);
    assert.deepEqual(texts(now)[1][0].filter(Boolean),contents);
    assert.deepEqual(now.rows.slice(1,-1).map(r=>r.cells[0].verticalMerge),
      count===1?[undefined]:['restart',...Array(count-1).fill('continue')]);
    assert.equal(master.colSpan,2);
    assert.equal(master.width.value,252);
    assert.equal(master.blocks[0].id,p.id);
    for(const list of [b.bookmarks,b.comments]){
      assert.equal(list.length,1);
      for(const key of Object.keys(a)) assert.equal(list[0][key],a[key]);
    }
    assert.deepEqual(b.fields.map(f=>[f.paragraphId,f.instruction,f.result]),[[p.id,'PAGE','1']]);
    const result={heading:head(now,t),start:master.id,appearance:appearance(master),anchor:a,field:'PAGE',count};
    if(count===4){
      const inserted=cell(now,2,0);
      assert.equal(inserted.colSpan,2);
      assert.equal(inserted.width.value,252);
      assert.deepEqual(now.rows[2].directRowProperties,{...rowStyle,conditionalRegion:{
        mask:'000000100000',flags:{firstRow:false,lastRow:false,firstColumn:false,lastColumn:false,
          oddHBand:true,evenHBand:false,oddVBand:false,evenVBand:false,firstRowFirstColumn:false,
          firstRowLastColumn:false,lastRowFirstColumn:false,lastRowLastColumn:false},
      }});
      result.continuation={...appearance(inserted),...rowStyle};
    }
    return result;
  };
  await trial(s,'D067','merged-row-insert',rowAdd(t,1),check(4),['TB-02','WC-045']);
  await trial(s,'D067','merged-row-middle-delete',rowDel(table(s),2),check(3));
  await trial(s,'D067','merged-row-promote',rowDel(table(s),1),check(2),['TB-02','WC-046']);
  await trial(s,'D067','merged-row-collapse',rowDel(table(s),1),check(1),['TB-02','WC-046']);
  s.close();
}
{
  const s=next('D067'),t=table(s);
  rows(s,1,2,0);
  await trial(s,'D067','merged-row-tail-delete',rowDel(table(s),2),doc=>{
    const now=table(doc);
    assert.equal(cell(now,1,0).verticalMerge,undefined);
    assert.equal(cell(now,1,0).id,cell(t,1,0).id);
    return {heading:head(now,t),surviving:cell(now,1,0).id};
  });
  s.close();
}
{
  const s=next('D067'),t=table(s);
  rows(s,1,3);
  const original=texts(table(s));
  const check=span=>doc=>{
    const now=table(doc);
    assert.deepEqual(now.columnWidths,Array(span+1).fill(126));
    assert.equal(now.width.value,126*(span+1));
    for(let i=1;i<=3;i++){
      const first=cell(now,i,0);
      assert.equal(first.colSpan??1,span);
      assert.equal(first.width.value,126*span);
      assert.equal(first.verticalMerge,i===1?'restart':'continue');
      assert.equal(cell(now,i,1).id,cell(t,i,2).id);
      assert.deepEqual(texts(now)[i],original[i]);
    }
    return {span,grid:now.columnWidths,cellWidth:cell(now,1,0).width.value,outer:now.width.value};
  };
  await trial(s,'D067','merged-column-insert',colAdd(table(s),1,0,1),check(3),['TB-02','WC-047']);
  await trial(s,'D067','merged-column-delete',colDel(table(s),0,1),check(2),['TB-02','WC-048']);
  await trial(s,'D067','merged-column-reduce',colDel(table(s),0,1),check(1),['TB-02','WC-048']);
  s.close();
}
{
  const s=next('D067'),t=table(s),ids=['TB-02','WC-048'];
  const check=columns=>doc=>{
    const now=table(doc);
    assert.deepEqual(now.columnWidths,Array(columns.length).fill(126));
    assert.equal(now.width.value,126*columns.length);
    assert.deepEqual(texts(now),texts(t).map(r=>columns.map(i=>r[i])));
    return {columns,grid:now.columnWidths,outer:now.width.value};
  };
  await trial(s,'D067','rightmost-column-delete',colDel(t,0,2),check([0,1]),ids);
  await trial(s,'D067','ordinary-column-delete',colDel(table(s),0,0),check([1]),ids);
  denied(s,'D067','sole-column-delete',colDel(table(s),0,0),/at least one column/u,ids);
  s.close();
}
for(const axis of ['row','column']){
  for(const [kind,command,pattern] of [['bookmark',bookmark,/bookmark crosses/iu],['comment',comment,/comment crosses/iu]]){
    const s=next('D067'),t=table(s);
    apply(s,command(mark(cell(t,1,0).blocks[0],cell(t,4,2).blocks[0])));
    denied(s,'D067',axis+'-partial-'+kind,axis==='row'?rowDel(t,1):colDel(t,0,0),pattern);
    s.close();
  }
}
for(const axis of ['row','column']){
  const seed=next('D067'),t=table(seed);
  apply(seed,page(cell(t,1,0).blocks[0]));
  // Move only the field terminator across the row/column boundary on a private copy.
  const bytes=unzipSync(seed.save()), xml=strFromU8(bytes[main]);
  seed.close();
  const end=xml.match(/<w:r><w:fldChar w:fldCharType="end"\s*\/><\/w:r>/u)?.[0];
  assert.ok(end);
  const noEnd=xml.replace(end,'');
  const target=noEnd.indexOf('</w:p>',noEnd.indexOf('4300011A'));
  assert.ok(target>0);
  bytes[main]=strToU8(noEnd.slice(0,target)+end+noEnd.slice(target));
  const s=next('D067',zipSync(bytes)),now=table(s);
  denied(s,'D067',axis+'-partial-field',axis==='row'?rowDel(now,1):colDel(now,0,0),/field crosses/iu);
  s.close();
}
for (const axis of ['row','column']){
  const s=next('D067'),t=table(s),target=cell(t,1,0).blocks[0],outside=cell(t,4,2).blocks[0];
  apply(s,bookmark(mark(target)));
  for (const p of [target,outside]){
    apply(s,comment(mark(p)));
    const commentId=word(s).comments.at(-1).id;
    apply(s,{kind:'word.replyComment',commentId,author,date,text:'Reply'});
    apply(s,{kind:'word.createCommentTask',commentId,actor:{userId:'Reviewer:1',userName:author,userProvider:'AD'},
      time:date,title:'Review'});
  }
  apply(s,page(target));
  apply(s,{kind:'word.insertField',paragraphId:outside.id,offset:outside.text.length,instruction:'REF Across',result:'C',representation:'simple'});
  const [removed,reply,...retained]=word(s).comments;
  assert.equal(retained.length,2);
  assert.equal(reply.replyToCommentId,removed.id);
  assert.ok(removed.taskIds?.length&&retained[0].taskIds?.length);
  const verify=doc=>{
    const w=word(doc);
    assert.deepEqual(w.comments,retained);
    assert.equal(w.bookmarks.length,0);
    assert.deepEqual(w.fields.map(f=>[f.paragraphId,f.instruction,f.result]),[[outside.id,'REF Across','C']]);
    const beforeRefresh=doc.save(),packed=unzipSync(beforeRefresh);
    const xml=name=>strFromU8(packed['word/'+name+'.xml']);
    assert.equal(xml('comments').match(/<w:comment /gu).length,2);
    assert.equal(xml('commentsExtended').match(/<w15:commentEx /gu).length,2);
    assert.equal(xml('commentsExtended').match(/w15:paraIdParent=/gu).length,1);
    assert.equal(xml('tasks').match(/<t:Task /gu).length,1);
    assert.ok(!xml('commentsIds').includes(removed.durableId));
    assert.ok(!xml('tasks').includes(removed.taskIds[0]));
    assert.ok(xml('commentsIds').includes(retained[0].durableId));
    assert.ok(xml('tasks').includes(retained[0].taskIds[0]));
    const receipt=doc.apply({kind:'word.refreshFields',fieldIds:[w.fields[0].id],report:true});
    assert.equal(receipt.changed,false);
    assert.equal(receipt.diagnostics[0].reason,'field-bookmark-missing');
    assert.deepEqual(doc.save(),beforeRefresh);
    return {removed:[removed.id,reply.id],survived:w.comments.map(c=>c.id),threads:1,taskCount:1,
      ref:receipt.diagnostics[0].reason,cache:w.fields[0].result};
  };
  await trial(s,'D067',axis+'-remove-anchored-thread',axis==='row'?rowDel(t,1):colDel(t,0,0),verify);
  s.close();
}
for(const resolution of ['accept','reject']){
  const s=next('D067'),t=table(s),p=cell(t,1,0).blocks[0];
  rows(s,1,2);
  apply(s,{kind:'word.setTrackChanges',enabled:true});
  apply(s,{...rowDel(t,1),revisionAuthor:author,revisionDate:date});
  const revisionId=word(s).revisions.at(-1).id;
  await trial(s,'D067','revision-merged-'+resolution,{kind:'word.resolveRevision',revisionId,resolution},doc=>{
    const now=table(doc);
    assert.equal(now.rows.length,resolution==='accept'?4:5);
    assert.equal(cell(now,1,0).verticalMerge,resolution==='accept'?undefined:'restart');
    assert.equal(cell(now,1,0).blocks[0].id,p.id);
    assert.equal(word(doc).revisions.length,0);
    return {heading:head(now,t),start:p.id,resolution};
  });
  s.close();
}
{
  const base=next('D067');
  rows(base,1,2,0);
  const raw=unzipSync(base.save()),xml=strFromU8(raw[main]);
  base.close();
  for(const [r,c,index] of [[1,0,2],[1,0,1],[2,0,1],[2,1,1]]){
    let n=-1;
    const wrap=child=>'<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>'+child+'</w:sdtContent></w:sdt>';
    raw[main]=strToU8(xml.replace(/<w:tc\b.*?<\/w:tc>/gsu,x=>++n===r*3+c?wrap(x):x));
    const s=next('D067',zipSync(raw)),t=table(s),cmd=rowDel(t,index);
    if(!c) denied(s,'D067','locked-merge-'+r+'-delete-'+index,cmd,/locked/iu);
    else {
      const intact=xml.match(/<w:tc\b.*?<\/w:tc>/gsu)[r*3+c];
      await trial(s,'D067','unrelated-locked-neighbor',cmd,doc=>{
        const now=table(doc),saved=strFromU8(unzipSync(doc.save())[main]);
        assert.equal(cell(now,1,0).verticalMerge,undefined);
        assert.equal(cell(now,1,1).id,cell(t,r,c).id);
        assert.ok(saved.includes(wrap(intact)));
        return {unchangedControl:cell(now,1,1).id};
      });
    }
    s.close();
  }
}
for(const axis of ['row','column']){
  const s=next('D067'),t=table(s);
  const from=cell(t,1,0).blocks[0],to=cell(t,axis==='row'?1:3,axis==='row'?2:0).blocks[0];
  apply(s,bookmark(mark(from,to)));
  apply(s,comment(mark(from,to)));
  await trial(s,'D067',axis+'-both-endpoints',axis==='row'?rowDel(t,1):colDel(t,0,0),doc=>{
    const w=word(doc);
    assert.equal(w.bookmarks.length,0);
    assert.equal(w.comments.length,0);
    const xml=strFromU8(unzipSync(doc.save())[main]);
    assert.doesNotMatch(xml,/<w:(bookmark(Start|End)|comment(Range(Start|End)|Reference))\b/u);
    return {removedStart:from.id,removedEnd:to.id,comments:0,bookmarks:0};
  });
  s.close();
}
{
  const s=next('D133'),first=word(s).blocks[0].id;
  apply(s,{kind:'word.insertTable',rows:2,columns:1,afterParagraphId:first});
  const t=table(s);
  await trial(s,'D133','explicit-last-column',{kind:'word.deleteLastTableBand',...row(t,0),cellId:cell(t,0,0).id,axis:'column'},doc=>{
    assert.equal(table(doc),undefined);
    assert.equal(word(doc).blocks[0].id,first);
    return {bodyParagraph:first,remainingTables:0};
  },['WC-048']);
  s.close();
}
await finish();
