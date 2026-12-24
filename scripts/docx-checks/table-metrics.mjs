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
import { installed } from '../document-check.mjs';
// Run after check-docx-table-look.mjs with the same directory of inserted tables.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
import { tableDeclarationProbe } from '../docx-table-declarations.mjs';

const output = resolve(process.argv[2] ?? 'dist/test-results/docx-table-look');
const first = t => t.rows[0].cells[0];
const anchors = [{id:'756',name:'OuterRange',start:0,end:15},{id:'757',name:'InnerRange',start:5,end:10}];
const table = s => s.ast().word.blocks.find(b=>b.type==='table');
const grid = (s,t) => readDocxAgentView(s.ast(),{scope:'table',id:t.id,limit:32}).word;

function markCells(xml) {
  return xml.replace(/<w:tbl\b.*?<\/w:tbl>/su,source=>{
    let index=0;
    const changed=source.replace(/(<w:p\b[^>]*>)<w:r\/>/gu,(_,p)=>{
      const i=index++;
      const start=anchors.find(a=>a.start===i);
      const end=anchors.find(a=>a.end===i);
      return p+(start?'<w:bookmarkStart w:id="'+start.id+'" w:name="'+start.name+'"/>':'')+
        '<w:r><w:t>C'+i+'</w:t></w:r>'+(end?'<w:bookmarkEnd w:id="'+end.id+'"/>':'');
    });
    assert.equal(index,16);
    return changed;
  });
}
function rangeCheck(s,t) {
  assert.deepEqual(t.columnWidths,[62,62,62,62]);
  const range=t.rows.flatMap(row=>row.cells.flatMap(c=>c.blocks.filter(b=>b.type==='paragraph'&&b.text)));
  const starts=[];
  assert.equal(range.length,16);
  for(const {id,name,start,end} of anchors) {
    const a=range.find(p=>p.text==='C'+start), b=range.find(p=>p.text==='C'+end);
    const bm=s.ast().word.bookmarks.find(m=>m.name===name);
    assert.deepEqual(bm,{id,name,startParagraphId:a.id,endParagraphId:b.id,startOffset:0,endOffset:b.text.length});
    starts.push(bm);
  }
  return starts;
}
function afterMerge(s,t,expected) {
  const view=grid(s,t);
  assert.equal(view.gridIssues,undefined);
  const coverage=[];
  for(const [i,row] of t.rows.entries()){
    const cols=row.cells.map(c=>[c.gridColumnIndex,c.colSpan??1]);
    assert.deepEqual(cols,i===1||i===2?[[0,1],[1,2],[3,1]]:[[0,1],[1,1],[2,1],[3,1]]);
    coverage.push(cols);
  }
  const master=t.rows[1].cells[1], tail=t.rows[2].cells[1];
  assert.equal(master.verticalMerge,'restart');
  assert.equal(tail.verticalMerge,'continue');
  assert.equal(view.items[1].cells[1].masterCellId,master.id);
  assert.equal(view.items[2].cells[1].masterCellId,master.id);
  const texts=master.blocks.map(b=>b.text).filter(Boolean);
  assert.deepEqual(texts,['C5','C6','C9','C10']);
  assert.equal(first(t).blocks[0].text,'C0');
  assert.equal(t.rows.at(-1).cells.at(-1).blocks.at(-1).text,'C15');
  const bookmarks=rangeCheck(s,t);
  assert.deepEqual(bookmarks,expected);
  return {coverage,master:master.id,continuation:tail.id,texts,bookmarks};
}
async function run(family) {
  const {strict,report,session,edit,tag,element}=tableDeclarationProbe(output,family);
  let expected;
  await edit('cross-row',['WM-06'],{transform:markCells},(s,t)=>{
    expected=rangeCheck(s,t);
    const cellIds=t.rows.slice(1,3).flatMap(r=>r.cells.slice(1,3)).map(c=>c.id);
    s.apply({kind:'word.mergeTableCells',tableId:t.id,startCellId:cellIds[0],endCellId:cellIds.at(-1),cellIds});
    afterMerge(s,table(s),expected);
    s.undo();
    assert.deepEqual(rangeCheck(s,table(s)),expected);
    assert.deepEqual(table(s).rows.map(r=>r.cells.length),[4,4,4,4]);
    s.redo();
    afterMerge(s,table(s),expected);
  },(t,xml,s)=>afterMerge(s,t,expected));

  // Deliberately interrupt one vertical chain between the anchor and a later continuation.
  const interrupted=session({transform:xml=>{
    let i=0;
    return xml.replace(/<w:tbl\b.*?<\/w:tbl>/su,src=>src.replace(/<\/w:tcPr>/gu,end=>{
      const cell=i++;
      return (cell===1?tag('vMerge','w:val="restart"'):cell===9?tag('vMerge'):'')+end;
    }));
  }});
  const t=table(interrupted), before=interrupted.save();
  const issues=grid(interrupted,t).gridIssues;
  assert.deepEqual(issues,[{tableId:t.id,cellId:t.rows[2].cells[1].id,row:3,column:2,reason:'orphan-continuation'}]);
  assert.throws(()=>interrupted.apply({kind:'word.deleteTableRow',tableId:t.id,rowId:t.rows[1].id}),e=>e.code==='docx-invalid-table-grid');
  assert.deepEqual(interrupted.save(),before);
  report.cases.push({id:['WM-06'],issues,rejected:true,unchanged:true});
  interrupted.close();

  const fixed=value=>({type:'points',value}), percent=value=>({type:'percent',value}), auto={type:'auto'};
  const onDisk=({type,value})=>type==='percent'?['pct',strict?value+'%':String(value*50)]:
    [type==='points'?'dxa':'auto',strict?(value??0)+'pt':String((value??0)*20)];
  const dimension=(tagName,width)=>{
    const [type,w]=onDisk(width);
    return tag(tagName,'w:w="'+w+'" w:type="'+type+'"');
  };
  const header={height:21,heightRule:'exact',repeatHeader:true,cantSplit:true};
  const body={height:22,heightRule:'at-least',repeatHeader:false,cantSplit:false};
  for(const [width,ex,cell] of [[auto,percent(60),fixed(43)],[fixed(242),auto,percent(25)],[percent(75),fixed(88),auto]]) {
    const layout=width.type==='points'?'fixed':'autofit';
    const row=element('tblPrEx',dimension('tblW',ex)+element('tblCellMar',dimension('top',fixed(4))));
    await edit('preferred-'+width.type,['WM-07'],{row},(s,t)=>{
      const tableId=t.id;
      assert.deepEqual(t.rows[0].rowExceptionProperties.width,ex);
      s.apply({kind:'document.batch',commands:[
        {kind:'word.setTableProperties',tableId,properties:{layout,width,cellMargins:{top:9,bottom:7}}},
        {kind:'word.setTableRowProperties',tableId,rowId:t.rows[0].id,properties:header},
        {kind:'word.setTableRowProperties',tableId,rowId:t.rows[1].id,properties:body},
        {kind:'word.setTableCellProperties',tableId,cellId:first(t).id,properties:{width:cell,margins:{left:5,right:6},textDirection:'tbRl'}},
      ]});
    },(t,xml)=>{
      const r=t.rows[0], c=first(t), b=t.rows[1];
      assert.deepEqual(t.width,width);
      assert.equal(t.layout,layout);
      assert.deepEqual(t.directTableProperties.width,width);
      assert.deepEqual(r.rowExceptionProperties.width,ex);
      assert.deepEqual(b.rowExceptionProperties,undefined);
      assert.deepEqual(r.directRowProperties,header);
      assert.deepEqual(b.directRowProperties,body);
      assert.deepEqual(c.width,cell);
      assert.deepEqual(c.directCellProperties.width,cell);
      assert.deepEqual(r.cells[1].width,fixed(62));
      assert.deepEqual(c.margins,{left:5,right:6,top:4,bottom:7});
      assert.deepEqual(b.cells[0].margins,{top:9,bottom:7});
      assert.equal(c.textDirection,strict?'rl':'tbRl');
      const entries=xml.match(/<w:tbl\b.*?<\/w:tbl>/su)[0].match(/<w:(?:tblW|tcW)\b[^>]*>/gu).slice(0,3);
      for(const [i,measure] of [width,ex,cell].entries()){
        const [type,w]=onDisk(measure);
        assert.ok(entries[i].includes('w:type="'+type+'"')&&entries[i].includes('w:w="'+w+'"'),entries[i]);
      }
      return {layout,table:t.directTableProperties.width,row:r.rowExceptionProperties.width,cell:c.directCellProperties.width,entries,
        header:r.directRowProperties,body:b.directRowProperties,cellMargins:c.margins,bodyMargins:b.cells[0].margins,direction:c.textDirection};
    });
  }
  writeFileSync(join(output,'table-metrics-'+family+'.json'),JSON.stringify(report,null,2)+'\n');
  console.log(family,report.edits.length,'edits,',report.cases.length,'damaged grid');
}
for(const family of ['strict','transitional']) await run(family);
