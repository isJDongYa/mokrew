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
import { strFromU8, unzipSync } from 'fflate';
import { tableRoundTrip } from './docx-table-roundtrip.mjs';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

const {next,trial,denied,finish,apply,table,word,cell,main,hash,root,report}=await tableRoundTrip('table-reshape','TB-03',[
  ['D008','docx-01-operations-handbook.docx','07aca519153f'],
  ['D011','docx-04-multilingual-formatting.docx','629a721c6698'],
  ['D032','docx-21-valve-handover-table-layout.docx','fc35d3f94c47'],
  ['D067','docx-43-east-canal-shift-register.docx','9d0919499897'],
]);
const image='docx-72-berth-route.png', png=readFileSync(join(root,image));
report.picture={name:image,sha256:hash(png)};
const picture=p=>({kind:'word.insertImage',paragraphId:p.id,offset:0,fileName:image,mimeType:'image/png',
  width:32,height:18,base64:png.toString('base64')});
const tables=s=>word(s).blocks.filter(b=>b.type==='table');
const paragraph=(t,r,c)=>cell(t,r,c).blocks[0];
const identity=t=>t.rows.map(r=>r.cells.map(c=>c.id));
const ids=t=>[t.id,...t.rows.flatMap(r=>[r.id,...r.cells.flatMap(c=>[c.id,...c.blocks.flatMap(b=>b.type==='table'?ids(b):[b.id??b.drawingId])])])];
const signature=blocks=>blocks.map(b=>b.type==='paragraph'?[b.id,hash(b.text),b.runs.map(r=>[!!r.bold,!!r.italic,!!r.image])]
  :b.type==='image'?[b.drawingId,b.resourceId,b.width,b.height]
  :[b.id,b.rows.map(r=>r.cells.map(c=>signature(c.blocks)))]);
const merge=(t,r,c,toRow,toColumn)=>{
  const cellIds=t.rows.slice(r,toRow+1).flatMap(row=>row.cells.slice(c,toColumn+1).map(x=>x.id));
  return {kind:'word.mergeTableCells',tableId:t.id,cellIds,startCellId:cellIds[0],endCellId:cellIds.at(-1)};
};
const split=(t,r,c,dimensions={})=>({kind:'word.splitTableCell',tableId:t.id,cellId:cell(t,r,c).id,...dimensions});
const reshape=(t,action,r=0,c=0)=>({kind:'word.reshapeTable',action,cellId:cell(t,r,c).id,tableId:t.id});
const splitTable=(t,i)=>({kind:'word.splitTable',tableId:t.id,rowId:t.rows[i].id});
const wc=code=>['TB-03',code];
const range=(p,q=p)=>({startParagraphId:p.id,startOffset:0,endParagraphId:q.id,endOffset:1});
const annotate=(s,p,q=p)=>{
  const anchor=range(p,q);
  apply(s,{kind:'word.insertBookmark',name:'Route',...anchor});
  apply(s,{kind:'word.addComment',...anchor,author:'Reviewer',text:'Review',date:'2026-12-16T00:00:00Z'});
  return anchor;
};
const checkAnchors=(doc,anchor)=>{
  for(const items of [word(doc).bookmarks,word(doc).comments]){
    assert.equal(items.length,1);
    for(const [key,value] of Object.entries(anchor)) assert.equal(items[0][key],value);
  }
};
const insertNested=(s,p)=>{
  apply(s,{kind:'word.insertTable',afterParagraphId:p.id,rows:2,columns:2,tableSizing:'fixed',columnWidth:30});
};
const edge=(style,color)=>({style,color,size:1.5});
const sides={left:edge('single','#A15021'),right:edge('double','#53115C'),
  top:edge('single','#005E26'),bottom:edge('double','#225A8A')};
{
  const s=next('D067'),initial=table(s);
  const a=paragraph(initial,1,0), b=paragraph(initial,1,1), c=paragraph(initial,2,0), d=paragraph(initial,2,1);
  apply(s,{kind:'word.setRunFormat',paragraphId:a.id,startOffset:0,endOffset:1,format:{bold:true}});
  apply(s,{kind:'word.setRunFormat',paragraphId:b.id,startOffset:0,endOffset:1,format:{italic:true}});
  insertNested(s,b);
  apply(s,picture(c));
  const anchor=annotate(s,b,d);
  const link=paragraph(table(s),4,2);
  apply(s,{kind:'word.insertField',paragraphId:link.id,offset:link.text.length,instruction:'REF Route',result:'A',representation:'simple'});
  for(const r of [1,2]) for(const j of [0,1]){
    const side=j?'right':'left',other=r===1?'top':'bottom';
    const borders={[side]:sides[side],[other]:sides[other]};
    apply(s,{kind:'word.setTableCellProperties',tableId:initial.id,cellId:cell(initial,r,j).id,properties:{borders}});
  }
  const t=table(s),cmd=merge(t,1,0,2,1);
  const selected=t.rows.slice(1,3).flatMap(r=>r.cells.slice(0,2));
  const blocks=selected.flatMap(c=>c.blocks),order=signature(blocks);
  const inner=blocks.find(b=>b.type==='table');
  assert.ok(inner&&blocks.find(b=>b.id===c.id).runs.some(r=>r.image));
  const malformed={...cmd,cellIds:cmd.cellIds.slice(0,3)};
  denied(s,'D067','missing-corner',malformed,/rectangle/iu,wc('WC-049'));
  denied(s,'D067','repeated-corner',{...cmd,cellIds:[...cmd.cellIds,cmd.cellIds[2]]},/rectangle/iu,wc('WC-049'));
  const foreign=cell(inner,0,0).id;
  denied(s,'D067','cross-table',{...cmd,endCellId:foreign},/selection/iu,wc('WC-049'));
  denied(s,'D067','foreign-injected',{...cmd,cellIds:[...cmd.cellIds,foreign]},/rectangle/iu,wc('WC-049'));
  denied(s,'D067','batch-rollback',{kind:'document.batch',commands:[
    {kind:'word.setTableCellProperties',tableId:t.id,cellId:cmd.startCellId,properties:{verticalAlign:'center'}},malformed,
  ]},/rectangle/iu,wc('WC-049'));
  const verify=merged=>doc=>{
    const u=table(doc),first=cell(u,1,0);
    assert.equal(u.id,t.id);
    assert.deepEqual(u.columnWidths,t.columnWidths);
    assert.equal(first.id,cmd.startCellId);
    assert.deepEqual(signature(first.blocks),order);
    checkAnchors(doc,anchor);
    assert.deepEqual(word(doc).fields.map(f=>[f.paragraphId,f.instruction,f.result]),[[link.id,'REF Route','A']]);
    const live=ids(u);
    assert.equal(live.length,new Set(live).size);
    const outside=t.rows.map(row=>row.cells.at(-1).id);
    assert.deepEqual(u.rows.map(row=>row.cells.at(-1).id),outside);
    for(const r of [1,2]){
      const left=cell(u,r,0), right=cell(u,r,merged?0:1),side=r===1?'top':'bottom';
      assert.equal(left.id,cell(t,r,0).id);
      assert.equal(left.width.value,merged?252:126);
      assert.deepEqual(left.borders.left,sides.left);
      assert.deepEqual(right.borders.right,sides.right);
      for(const fragment of [left,right]) assert.deepEqual(fragment.borders[side],sides[side]);
      if(merged){
        assert.equal(left.verticalMerge,r===1?'restart':'continue');
        assert.equal(left.colSpan,2);
      }else{
        assert.equal(left.borders.right,undefined);
        assert.equal(right.borders.left,undefined);
        assert.equal(left.verticalMerge,undefined);
        assert.equal(right.width.value,126);
        assert.ok(!ids(t).includes(right.id));
        assert.deepEqual(right.blocks.map(b=>b.text),['']);
      }
      if(r===2) assert.deepEqual(left.blocks.map(b=>b.text),['']);
    }
    return {blocks:first.blocks.map(b=>b.id??b.drawingId),orderHash:hash(JSON.stringify(order)),anchor,sides,field:link.id,
      cells:identity(u).slice(1,3),nested:inner.id};
  };
  await trial(s,'D067','rich-rectangle',cmd,verify(true),wc('WC-049'));
  const merged=table(s);
  denied(s,'D067','continue-split',split(merged,2,0),/start of the vertically merged/iu,wc('WC-050'));
  denied(s,'D067','continue-merge',merge(merged,2,0,2,1),/entire vertically merged/iu,wc('WC-049'));
  denied(s,'D067','truncated-merge',merge(merged,1,0,1,1),/entire vertically merged/iu,wc('WC-049'));
  denied(s,'D067','merged-transpose',reshape(merged,'transpose'),/合并/iu);
  await trial(s,'D067','rich-split',split(merged,1,0),verify(false),wc('WC-050'));
  s.close();
}
{
  const s=next('D032'),t=table(s),[first,...rest]=t.rows;
  denied(s,'D032','split-at-top',splitTable(t,0),/below the first/iu,wc('WC-051'));
  await trial(s,'D032','split-after-heading',splitTable(t,1),doc=>{
    const blocks=word(doc).blocks,i=blocks.findIndex(b=>b.id===t.id);
    const [a,gap,b]=blocks.slice(i,i+3);
    assert.equal(tables(doc).length,3);
    assert.equal(a.type,'table');
    assert.equal(gap.type,'paragraph');
    assert.equal(gap.text,'');
    assert.equal(b.type,'table');
    assert.notEqual(b.id,t.id);
    assert.deepEqual(a.rows.map(r=>r.id),[first.id]);
    assert.deepEqual(b.rows.map(r=>r.id),rest.map(r=>r.id));
    assert.equal(a.rows[0].repeatHeader,true);
    assert.ok(b.rows.every(row=>!row.repeatHeader));
    assert.deepEqual([...identity(a),...identity(b)],identity(t));
    for(const half of [a,b]){
      assert.deepEqual(half.columnWidths,t.columnWidths);
      assert.equal(half.styleId,t.styleId);
      assert.deepEqual(half.look,t.look);
    }
    return {tables:[a.id,b.id],separator:gap.id,headers:[1,0],widths:a.columnWidths};
  },wc('WC-051'));
  s.close();
}
{
  const s=next('D032'),t=table(s);
  apply(s,{kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[1].id,properties:{repeatHeader:true}});
  await trial(s,'D032','split-after-two-headings',splitTable(t,2),doc=>{
    const [a,b]=tables(doc);
    assert.deepEqual(a.rows.map(r=>r.repeatHeader),[true,true]);
    assert.ok(b.rows.length===1&&!b.rows[0].repeatHeader);
    assert.deepEqual([...identity(a),...identity(b)],identity(t));
    return {headings:[2,0],second:b.id};
  },wc('WC-051'));
  s.close();
}
{
  const s=next('D032'),t=table(s);
  apply(s,merge(t,0,0,1,0));
  denied(s,'D032','split-through-merge',splitTable(table(s),1),/纵向合并/iu,wc('WC-051'));
  s.close();
}
{
  const s=next('D067'),t=table(s);
  apply(s,merge(t,1,0,1,2));
  const before=table(s);
  await trial(s,'D067','split-three-to-two',split(before,1,0,{rows:1,columns:2}),doc=>{
    const now=table(doc);
    assert.deepEqual(now.columnWidths,[126,63,63,126]);
    assert.deepEqual(now.rows[1].cells.map(c=>[c.colSpan,c.width.value]),[[2,189],[2,189]]);
    assert.deepEqual(signature(cell(now,1,0).blocks),signature(cell(before,1,0).blocks));
    assert.equal(cell(now,1,1).blocks[0].text,'');
    for(const i of [0,2,3,4]){
      assert.deepEqual(identity(now)[i],identity(t)[i]);
      assert.deepEqual(now.rows[i].cells.map(c=>c.width.value),[126,126,126]);
      assert.equal(cell(now,i,1).colSpan,2);
    }
    return {grid:now.columnWidths,retained:cell(now,1,0).id,added:cell(now,1,1).id};
  },wc('WC-050'));
  s.close();
}
{
  const s=next('D067'),t=table(s);
  apply(s,{kind:'word.setTableCellProperties',tableId:t.id,cellId:cell(t,1,1).id,properties:{borders:sides}});
  await trial(s,'D067','subdivide-ordinary',split(t,1,1,{rows:2,columns:2}),doc=>{
    const now=table(doc);
    assert.equal(now.rows.length,6);
    assert.deepEqual(now.columnWidths,[126,63,63,126]);
    for(const r of [1,2]) for(const c of [1,2]){
      const item=cell(now,r,c);
      assert.deepEqual(item.borders,{[r===1?'top':'bottom']:r===1?sides.top:sides.bottom,
        [c===1?'left':'right']:c===1?sides.left:sides.right});
    }
    return {grid:now.columnWidths,sides};
  });
  s.close();
}
{
  const s=next('D032'),t=table(s),p=paragraph(t,1,0);
  const anchor=annotate(s,p);
  insertNested(s,p);
  const container=cell(table(s),1,0), child=container.blocks.find(b=>b.type==='table');
  apply(s,picture(paragraph(child,0,0)));
  const saved=table(s);
  await trial(s,'D032','transpose-annotated-nested',{...reshape(t,'transpose'),repeatHeader:true},doc=>{
    const now=table(doc);
    assert.equal(now.width.value,398);
    assert.deepEqual(now.columnWidths,[132.65,132.7,132.65]);
    assert.deepEqual(now.rows.map(r=>!!r.repeatHeader),[true,false]);
    assert.equal(now.id,t.id);
    for(const [r,row] of saved.rows.entries()) for(const [c,item] of row.cells.entries()){
      assert.equal(cell(now,c,r).id,item.id);
      assert.deepEqual(signature(cell(now,c,r).blocks),signature(item.blocks));
    }
    checkAnchors(doc,anchor);
    return {original:identity(saved),transposed:identity(now),anchor,child:child.id,twips:now.width.value*20};
  });
  s.close();
}
{
  const s=next('D032'),t=table(s);
  annotate(s,paragraph(t,1,0),paragraph(t,2,1));
  denied(s,'D032','transpose-cut-range',reshape(t,'transpose'),/range crosses/iu);
  s.close();
}
{
  const s=next('D008'),t=table(s),src=identity(t);
  denied(s,'D008','split-through-span',reshape(t,'splitColumn',1,3),/横向合并/);
  await trial(s,'D008','split-preserving-spans',reshape(t,'splitColumn',2,2),doc=>{
    const [left,right]=tables(doc);
    assert.equal(right.rows[4].cells[0].colSpan,2);
    assert.equal(left.rows[2].cells[1].verticalMerge,'restart');
    assert.equal(left.rows[3].cells[1].verticalMerge,'continue');
    assert.deepEqual(identity(left).map((row,i)=>[...row,...identity(right)[i]]),src);
    assert.deepEqual([...left.columnWidths,...right.columnWidths],t.columnWidths);
    return {widths:[left.columnWidths,right.columnWidths],rows:left.rows.length};
  });
  s.close();
}
for (const action of ['insertRight','insertDown','deleteLeft','deleteUp','splitColumn']){
  const s=next('D032'),t=table(s),src=identity(t);
  await trial(s,'D032','reshape-'+action,reshape(t,action,1,1),doc=>{
    const all=tables(doc),now=all[0];
    const matrix=identity(now).map(r=>r.map(id=>src.flat().indexOf(id)));
    const expected={
      insertRight:[[0,1,-1],[2,-1,3],[4,5,-1]],
      insertDown:[[0,1],[2,-1],[4,3],[-1,5]],
      deleteLeft:[[0,1],[2,-1],[4,5]],
      deleteUp:[[0,1],[2,5],[4,-1]],
      splitColumn:[[0],[2],[4]],
    };
    assert.deepEqual(matrix,expected[action]);
    let width=now.width.value;
    if(action==='splitColumn'){
      assert.equal(all.length,3);
      assert.deepEqual(identity(all[1]),src.map(row=>[row[1]]));
      assert.equal(all[1].rows[0].repeatHeader,true);
      width+=all[1].width.value;
    }
    assert.equal(width,398);
    return {matrix,twips:width*20};
  });
  s.close();
}
{
  const s=next('D011'),[a,divider,b]=[2,4,7].map(i=>word(s).blocks[i].id);
  apply(s,{kind:'word.insertTable',rows:2,columns:3,afterParagraphId:a});
  apply(s,{kind:'word.insertSectionBreak',afterParagraphId:divider,sectionStart:'nextPage'});
  const t=table(s),from=paragraph(t,0,0),u=word(s).blocks.filter(b=>b.type==='paragraph').map(p=>p.id);
  apply(s,picture(from));
  const base=table(s);
  const move=(paragraphId,position)=>({kind:'word.moveTable',paragraphId,position,tableId:t.id});
  const verify=(target,section,position)=>doc=>{
    const blocks=word(doc).blocks,sections=word(doc).sections;
    const index=blocks.findIndex(b=>b.id===t.id);
    assert.equal(sections.length,2);
    assert.equal(blocks[index+(position==='after'?-1:1)].id,target);
    assert.equal(index>=sections[1].startBlockIndex,section===1);
    assert.deepEqual(blocks.filter(b=>b.type==='paragraph').map(p=>p.id),u);
    assert.deepEqual(ids(table(doc)),ids(base));
    assert.deepEqual(signature([table(doc)]),signature([base]));
    return {target,section:section+1,position,index,secondStart:sections[1].startBlockIndex,table:t.id};
  };
  denied(s,'D011','move-to-self',move(from.id,'after'),/same body/iu,['WC-055']);
  await trial(s,'D011','move-next-section',move(b,'after'),verify(b,1,'after'),['WC-055']);
  await trial(s,'D011','move-back',move(a,'before'),verify(a,0,'before'),['WC-055']);
  s.close();
}
{
  const s=next('D067'),t=table(s);
  await trial(s,'D067','split-column-with-caption',reshape(t,'splitColumn',1,1),doc=>{
    const [a,b]=tables(doc);
    assert.equal(a.caption,t.caption);
    assert.equal(b.caption,t.caption);
    assert.equal(a.width.value+b.width.value,t.width.value);
    assert.deepEqual(identity(a).map((row,i)=>row.concat(identity(b)[i])),identity(t));
    return {columns:[a.columnWidths,b.columnWidths],captionPreserved:true};
  });
  s.close();
}
{
  const s=next('D067'),t=table(s),target=word(s).blocks.at(-1).id,tableId=t.id;
  const p=paragraph(t,1,0);
  insertNested(s,paragraph(t,2,1));
  const inner=outer=>cell(outer,2,1).blocks.find(b=>b.type==='table');
  const photo=outer=>cell(inner(outer),0,0).blocks.find(b=>b.type==='image');
  apply(s,picture(paragraph(inner(table(s)),0,0)));
  apply(s,{kind:'word.editList',action:'set',listType:'number',scope:'selected',startParagraphId:p.id,endParagraphId:p.id});
  const source=table(s), before=unzipSync(s.save());
  const list=paragraph(source,1,0);
  assert.ok(list.numberingId);
  assert.equal(source.styleId,'ShiftGrid');
  const command={kind:'word.pasteTable',tableId,afterParagraphId:target};
  const parts=['word/styles.xml','word/numbering.xml','word/_rels/document.xml.rels',photo(source).resourceId];
  const check=count=>doc=>{
    const now=tables(doc);
    assert.equal(now.length,count);
    assert.deepEqual(ids(now[0]),ids(source));
    const unique=now.flatMap(ids);
    assert.equal(unique.length,new Set(unique).size,'unique paragraph, table, row, cell and drawing identities');
    const packed=unzipSync(doc.save());
    for(const part of parts){
      assert.ok(packed[part],part);
      assert.deepEqual(packed[part],before[part]);
    }
    assert.equal(hash(packed[photo(source).resourceId]),hash(png));
    assert.equal(Object.keys(packed).filter(p=>p.startsWith('word/media/')).length,1);
    for(const typed of now){
      assert.equal(typed.styleId,source.styleId);
      assert.equal(typed.caption,source.caption);
      assert.deepEqual(typed.look,source.look);
      assert.deepEqual(inner(typed).columnWidths,[30,30]);
      assert.equal(photo(typed).resourceId,photo(source).resourceId);
      assert.equal(photo(typed).width,32);
      assert.equal(photo(typed).height,18);
      const numbered=paragraph(typed,1,0);
      assert.equal(numbered.numberingId,list.numberingId);
      assert.equal(numbered.numberingLevel,list.numberingLevel);
      assert.equal(numbered.listType,'number');
      assert.equal(numbered.text,list.text);
      assert.deepEqual(numbered.numberingDefinition,list.numberingDefinition);
    }
    const docXml=strFromU8(packed[main]);
    const links=Array.from(docXml.matchAll(/r:embed="([^"]+)"/gu),m=>m[1]);
    assert.equal(links.length,count);
    assert.equal(new Set(links).size,1);
    assert.ok(strFromU8(packed['word/_rels/document.xml.rels']).includes('Id="'+links[0]+'"'));
    return {tables:now.map(t=>t.id),nested:now.map(t=>inner(t).id),drawings:now.map(t=>photo(t).drawingId),
      tableStyle:source.styleId,numberingId:list.numberingId,imageRelation:links[0],
      resourceHashes:Object.fromEntries(parts.map(p=>[p,hash(packed[p])]))};
  };
  await trial(s,'D067','paste-live-table',command,check(2),['WC-056']);
  await trial(s,'D067','paste-live-table-again',command,check(3),['WC-056']);
  annotate(s,p);
  denied(s,'D067','paste-unmapped-annotation',command,/range markers/iu,['WC-056']);
  s.close();
}
await finish();
