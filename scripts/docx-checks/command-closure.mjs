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
import { source, digest, clean, section, body, setup, set, kind, select, missing } from '../docx-session-command.mjs';

const tab=(w,index=0)=>w.blocks.filter(b=>b.type==='table')[index];
const cell=(t,i,j)=>t.rows[i].cells[j];
const ct=c=>c.blocks.map(b=>b.text).join('\n');
const rows=t=>t.rows.map(r=>r.cells.map(ct));
const tbl=(name,t,args={})=>kind(name,{tableId:t.id,...args});
const bad=(cmd,...extra)=>[{...cmd,tableId:'word:table:'+'8'.repeat(32)},...extra];
const make=(s,text='A\tB\tC\tD\nE\tF\tG\tH\nI\tJ\tK\tL\nM\tN\tO\tP')=>{
  setup(s,kind('pasteTable',{text,afterParagraphId:s.ast().word.blocks[0].id}));
  return tab(s.ast().word);
};
const merge=(s,t,r,c,b,d)=>{
  const ids=t.rows.slice(r,b+1).flatMap(row=>row.cells.slice(c,d+1).map(x=>x.id));
  setup(s,tbl('mergeTableCells',t,{cellIds:ids,startCellId:ids[0],endCellId:ids.at(-1)}));
  return tab(s.ast().word);
};
const scan=(index=0,detail=[],limit=20)=>async({w,ui,query})=>{
  const t=tab(w,index);if(!t)return {paragraphs:await query('body',{limit:30})};
  const raw=await query('table',{id:t.id,limit});
  assert.deepEqual(rows(tab(ui,index)),rows(t));
  const header=raw.table,items=raw.items;
  assert.equal(header.rowCount,t.rows.length);assert.deepEqual(header.columnWidths,t.columnWidths);
  for(const k of ['width','alignment','layout','styleId','borders','floatingPosition'])assert.deepEqual(header[k],t[k]&&clean(t[k]));
  for(const [i,row]of items.entries()){
    assert.equal(row.id,t.rows[i].id);
    for(const k of ['height','heightRule','cantSplit'])assert.equal(row[k],t.rows[i][k]);
    assert.equal(row.repeatHeader,t.rows[i].repeatHeader===true);
    for(const [j,c]of row.cells.entries())assert.equal(c.id,cell(t,i,j).id);
  }
  const selected=[];
  for(const [i,j]of detail){
    const c=cell(t,i,j),view=await query('cell',{id:c.id});
    for(const k of ['width','margins','textDirection','borders','verticalAlign'])assert.deepEqual(view[k],c[k]&&clean(c[k]));
    selected.push(view);
  }
  return {header,items,selected};
};

for(const [dataType,column,permutation]of [['number',1,[0,2,3,4,1]],['text',0,[0,2,3,1,4]]]){
  select('WC-054','D067',dataType,(s,w)=>{
    const t=tab(w),command=tbl('sortTableRows',t,{headers:'first',column,order:'ascending',dataType});
    return {command,invalid:bad(command,{...command,column:99}),read:scan(),verify(a,b){
      const original=tab(a.w),after=tab(b.w);
      assert.ok(original.rows[0].repeatHeader&&after.rows[0].repeatHeader);
      const record=row=>row.cells.map(c=>c.blocks.map(p=>[p.id,p.text,p.runs.map(r=>[r.text,r.directFormat,r.styleId])]));
      assert.deepEqual(after.rows.map(record),permutation.map(i=>record(original.rows[i])));
      return {before:rows(original),after:rows(after),ids:after.rows.map(r=>r.cells[0].blocks[0].id)};
    }};
  });
}
select('WC-057','D067','empty-fields',(s,w)=>{
  const [p,q]=w.blocks.slice(6,8),lines=['\tX\t\t30\t','Y\t\t\t \t'];
  setup(s,set(p,lines[0]));setup(s,set(q,lines[1]));
  const command=kind('convertTextToTable',{startParagraphId:p.id,endParagraphId:q.id,separator:'tab'});
  return {command,invalid:[{...command,startParagraphId:missing},{...command,endOffset:1000}],read:scan(1),verify(a,b){
    const grid=b.value.items.map(r=>r.cells.map(c=>c.firstBlock.preview));
    assert.equal(b.value.header.columnCount,5);assert.deepEqual(grid,lines.map(t=>t.split('\t')));
    assert.deepEqual(rows(tab(b.w,1)),grid);assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
    return {lines,grid};
  }};
});
for(const separator of ['tab','comma','paragraph']){
  select('WC-058','D067',separator,(s,w)=>{
    const t=tab(w);
    setup(s,set(cell(t,1,2).blocks[0],'  Gauge verified  '));
    const merged=merge(s,t,1,0,1,1),command=tbl('convertTableToText',merged,{separator});
    return {command,invalid:bad(command,{...command,separator:'invalid'}),read:scan(),verify(a,b){
      const first=tab(a.w),joined=cell(first,1,0);
      assert.equal(joined.colSpan,2);assert.ok(joined.blocks.length>=2);
      const wanted=separator==='paragraph'?first.rows.flatMap(r=>r.cells.flatMap(c=>c.blocks.map(b=>b.text))):
        rows(first).map(r=>r.join(separator==='tab'?'\t':','));
      const got=b.value.paragraphs.items.slice(2,2+wanted.length).map(p=>p.preview);
      assert.deepEqual(got,wanted);assert.equal(tab(b.w),undefined);assert.ok(got.some(t=>t.endsWith('  Gauge verified  ')));
      return {separator,joined:ct(joined),got};
    }};
  });
}
for(const [type,value,layout]of [['points',358.25,'fixed'],['percent',67.5,'autofit']]){
  select('WC-059','D032',type,(s,w)=>{
    const first=tab(w,1),properties={width:{type,value},layout};
    const command=tbl('setTableProperties',first,{properties});
    if(type==='points')setup(s,{...command,properties:{width:{type:'percent',value:67.5},layout:'autofit'}});
    return {command,invalid:bad(command,{...command,properties:{width:{type:'percent',value:900}}}),
      read:scan(1,[[0,0],[1,1]]),verify(a,b){
        const start=a.value.header,end=b.value.header;
        assert.deepEqual(end.width,properties.width);assert.equal(end.layout,layout);
        assert.equal(end.styleId,start.styleId);assert.ok(start.styleId);
        for(const k of ['look','cellMargins','borders'])assert.deepEqual(end[k],start[k]);
        assert.deepEqual(tab(a.w,1).inheritedTableProperties,tab(b.w,1).inheritedTableProperties);
        assert.deepEqual(a.value.selected,b.value.selected);assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
        return {before:start.width,after:end.width,layout,style:end.styleId,inherited:digest(tab(b.w,1).inheritedTableProperties)};
      }};
  });
}
select('WC-061','D032','one-cell',(s,w)=>{
  const t=tab(w,1),c=cell(t,1,2),properties={verticalAlign:'bottom',textDirection:'tbRl',margins:{left:11,right:9,top:6,bottom:4}};
  const command=tbl('setTableCellProperties',t,{cellId:c.id,properties});
  return {command,invalid:bad(command,{...command,cellId:missing}),read:scan(1,[[1,2],[1,3]]),verify(a,b){
    for(const [k,v]of Object.entries(properties))assert.deepEqual(b.value.selected[0][k],v);
    assert.deepEqual(a.value.selected[1],b.value.selected[1]);
    const neighbors=t=>t.rows.flatMap(r=>r.cells.filter(v=>v.id!==c.id).map(c=>[ct(c),c.directCellProperties]));
    assert.deepEqual(neighbors(tab(a.w,1)),neighbors(tab(b.w,1)));
    return {cell:c.id,properties,unchanged:neighbors(tab(a.w,1)).length};
  }};
});

const sum=data=>data.reduce((total,x)=>total+Math.round(x*20),0);
for(const action of ['deleteLeft','deleteUp','insertDown','insertRight']){
  select('WC-052','D011',action,(s,w)=>{
    const t=make(s),target=cell(t,1,1),command=tbl('reshapeTable',t,{action,cellId:target.id});
    const invalid=bad(command,{...command,action:'truncate'});
    if(action.startsWith('delete')){
      const protectedCell=cell(t,0,0);
      setup(s,picture(protectedCell.blocks[0].id,0,24,18));
      invalid.push({...command,cellId:protectedCell.id});
    }
    return {command,invalid,read:scan(),verify(a,b){
      const before=rows(tab(a.w)),now=rows(tab(b.w));
      const values=now.flat().filter(Boolean).sort();
      const kept=before.flat().filter(x=>x!==(action.startsWith('delete')?'F':null)).sort();
      assert.deepEqual(values,kept);
      if(action==='deleteLeft')assert.deepEqual(now[1],['E','G','H','']);
      if(action==='deleteUp')assert.deepEqual(now.map(row=>row[1]),['B','J','N','']);
      if(action==='insertRight')assert.deepEqual(now[1],['E','','F','G','H']);
      if(action==='insertDown')assert.deepEqual(now.map(row=>row[1]),['B','','F','J','N']);
      return {before,now,removed:before.flat().filter(x=>!values.includes(x))};
    }};
  });
}
for(const axis of ['row','column']){
  select('WC-053','D011',axis,(s,w)=>{
    const vertical=axis==='column';
    let t=make(s);
    t=vertical?merge(s,t,1,1,2,1):merge(s,t,1,1,1,2);
    t=vertical?merge(s,t,0,2,0,3):merge(s,t,2,0,3,0);
    const band=(i,j,position='before')=>tbl('reorderTableBand',t,{axis,position,
      fromId:vertical?cell(t,3,i).id:t.rows[i].id,toId:vertical?cell(t,3,j).id:t.rows[j].id});
    const command=band(1,0);
    return {command,invalid:bad(command,band(1,3),band(2,0)),read:scan(),verify(a,b){
      const before=rows(tab(a.w)),after=rows(tab(b.w));
      const expected=before.map(row=>[...row]);
      if(vertical)for(const row of expected)[row[0],row[1]]=[row[1],row[0]];
      else [expected[0],expected[1]]=[expected[1],expected[0]];
      assert.deepEqual(after,expected);
      const master=vertical?b.value.items[1].cells[0]:b.value.items[0].cells[1];
      assert.equal(vertical?master.rowSpan:master.colSpan,2);
      assert.ok(!b.value.header.gridIssues);
      return {axis,before,after,span:vertical?master.rowSpan:master.colSpan};
    }};
  });
}
select('WC-067','D011','spanning-cell',(s,w)=>{
  const t=merge(s,make(s),1,0,1,1),command=tbl('resizeTableColumn',t,{column:1,delta:7.5,measuredColumns:[80,85,90,95]});
  return {command,invalid:bad(command,{...command,delta:98}),read:scan(0,[[1,0],[2,1],[2,2]]),verify(a,b){
    const {header,selected}=b.value;assert.deepEqual(header.columnWidths,[80,92.5,82.5,95]);
    assert.equal(sum(header.columnWidths),sum(command.measuredColumns));
    assert.deepEqual(selected.map(c=>c.width.value),[172.5,92.5,82.5]);assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
    return {measured:command.measuredColumns,widths:header.columnWidths,spanning:selected[0].width};
  }};
});
select('WC-069','D032','uneven-columns',(s,w)=>{
  const t=tab(w,1),command=tbl('distributeTableColumns',t,{startCellId:cell(t,1,2).id,endCellId:cell(t,1,0).id});
  return {command,invalid:bad(command,{...command,startCellId:command.endCellId}),read:scan(1),verify(a,b){
    const before=a.value.header.columnWidths,widths=b.value.header.columnWidths;
    assert.equal(sum(before),sum(widths));assert.deepEqual(widths,[106.7,106.65,106.65,95]);
    assert.deepEqual(rows(tab(a.w,1)),rows(tab(b.w,1)));
    return {before,widths,totalTwips:sum(widths)};
  }};
});
for(const mixed of [false,true]){
  select('WC-068','D032',mixed?'minimum':'fixed',(s,w)=>{
    const t=tab(w,1);
    if(mixed)setup(s,tbl('setTableRowProperties',t,{rowId:t.rows[1].id,properties:{height:42,heightRule:'at-least'}}));
    const command=tbl('distributeTableRows',t,{startRowId:t.rows[0].id,endRowId:t.rows[2].id});
    return {command,invalid:bad(command,{...command,endRowId:command.startRowId}),read:scan(1),verify(a,b){
      const heights=v=>v.items.map(i=>i.height);
      const before=heights(a.value),after=heights(b.value);
      assert.equal(sum(before),sum(after));assert.deepEqual(after,[43.35,43.35,43.3,32]);
      const rules=b.value.items.map(i=>i.heightRule);
      assert.deepEqual(rules,[...Array(3).fill(mixed?'at-least':'exact'),'exact']);
      assert.deepEqual(b.value.items[3],a.value.items[3]);
      return {before,after,rules,totalTwips:sum(before)};
    }};
  });
}

for(const tall of [false,true]){
  select('WC-060','D010',tall?'tall':'short',(s,w)=>{
    const t=tab(w);
    setup(s,tbl('setTableRowProperties',t,{rowId:t.rows[0].id,properties:{repeatHeader:false,cantSplit:false}}));
    if(tall){
      setup(s,set(cell(t,1,0).blocks[0],'Long line in the registry.\n'.repeat(95)+'END'));
      assert.equal(t.rows[1].cantSplit,true);
    }
    const command=tbl('setTableRowProperties',t,{rowId:t.rows[0].id,properties:{repeatHeader:true,cantSplit:true}});
    return {command,invalid:bad(command,{...command,rowId:missing}),read:scan(0,[],4),verify(a,b){
      const row=b.value.items[0];assert.ok(row.repeatHeader&&row.cantSplit);
      assert.deepEqual(a.value.items.slice(1),b.value.items.slice(1));
      assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
      return {repeatHeader:row.repeatHeader,cantSplit:row.cantSplit,tall,rows:tab(a.w).rows.length};
    }};
  });
}
const edge=(color='#376598',size=2,style='single')=>({style,color,size});
const patch=(t,r,c,borders)=>tbl('patchTableCellBorders',t,{cellId:cell(t,r,c).id,borders});
const conflict=(t)=>[
  patch(t,0,0,{right:edge('#CF3939',1)}),
  patch(t,0,1,{left:edge('#26568A',3)}),
];
select('WC-062','D011','competing',(s,w)=>{
  const t=make(s);for(const op of conflict(t))setup(s,op);
  const command=tbl('setTableBorderEdge',t,{edge:'insideVertical',border:edge('#245919',2)});
  return {command,invalid:bad(command,{...command,edge:'unknown'}),read:scan(0,[[0,0],[0,1]]),verify(a,b){
    const {selected,header}=b.value;
    assert.deepEqual(selected,a.value.selected);
    assert.deepEqual(header.borders.insideVertical,command.border);
    return {a:selected[0].borders.right,b:selected[1].borders.left,inside:command.border};
  }};
});
select('WC-063','D032','outside',(s,w)=>{
  const t=tab(w,1),line=edge('#AB412F',1,'dashed'),slash=edge('#624189',1.5);
  setup(s,tbl('setTableBorderEdge',t,{edge:'insideHorizontal',border:line}));
  setup(s,tbl('setTableCellProperties',t,{cellId:cell(t,1,0).id,properties:{borders:{diagonalDown:slash}}}));
  const command=tbl('setTableOuterBorders',t,{border:edge('#603040',2.25,'double')});
  return {command,invalid:bad(command,{...command,border:edge('#000000',17)}),read:scan(1,[[1,0]]),verify(a,b){
    const {header,selected}=b.value;assert.deepEqual(header.borders.insideHorizontal,line);
    assert.deepEqual(selected[0].borders.diagonalDown,slash);assert.deepEqual(selected,a.value.selected);
    for(const k of ['left','right','top','bottom'])assert.deepEqual(header.borders[k],command.border);
    assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
    return {borders:header.borders,cell:selected[0].borders};
  }};
});
select('WC-064','D011','merged-edge',(s,w)=>{
  const t=merge(s,make(s),0,0,0,1),stroke=edge();
  setup(s,patch(t,0,1,{left:edge('#4A7C21',1)}));
  const command=patch(t,0,0,{right:stroke,bottom:stroke});
  return {command,invalid:bad(command,{...command,borders:{invalid:stroke}}),read:scan(0,[[0,0],[0,1],[1,0],[1,1],[1,2]]),verify(a,b){
    const {selected,items}=b.value;assert.equal(items[0].cells[0].colSpan,2);
    assert.deepEqual(selected[0].borders.right,stroke);assert.deepEqual(selected[0].borders.bottom,stroke);
    assert.deepEqual(a.value.selected.slice(1),selected.slice(1));
    return {columns:items[0].cells.map(x=>x.column),target:selected[0].borders,adjacent:selected[1].borders,otherCells:4};
  }};
});
select('WC-066','D011','preferred',(s,w)=>{
  const t=make(s),command=tbl('resizeTable',t,{measuredColumns:[75,85,95,105],measuredRows:[],widthScale:1.15,heightScale:1});
  return {command,invalid:bad(command,{...command,widthScale:0}),read:scan(),verify(a,b){
    const {header}=b.value,widths=[86.25,97.75,109.25,120.75];
    assert.deepEqual(header.columnWidths,widths);assert.equal(header.width.value*20,sum(widths));
    assert.equal(header.layout,'fixed');assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
    const paper=section(b.w),max=paper.width-paper.margins.left-paper.margins.right;
    assert.ok(header.width.value<=max);
    return {widths,preferred:header.width,max};
  }};
});
select('WC-070','D011','position',(s,w)=>{
  const t=make(s),position={horizontal:'margin',vertical:'margin',x:28,y:64,left:8,right:9,top:10,bottom:11};
  setup(s,tbl('positionTable',t,{position:{...position,horizontal:'page',vertical:'page'}}));
  const command=tbl('positionTable',t,{position});
  return {command,invalid:bad(command,{...command,position:{...position,left:-1}}),read:scan(),verify(a,b){
    const before=a.value.header.floatingPosition,after=b.value.header.floatingPosition;
    assert.equal(before.horizontal.anchor,'page');assert.equal(before.vertical.anchor,'page');
    assert.deepEqual(after.horizontal,{anchor:'margin',offset:28});assert.deepEqual(after.vertical,{anchor:'margin',offset:64});
    assert.deepEqual(after.distances,{left:8,right:9,top:10,bottom:11});assert.deepEqual(rows(tab(b.w)),rows(tab(a.w)));
    return {before,after};
  }};
});

const fileName='docx-72-berth-route.png';
const picture=(paragraphId,offset,width,height)=>kind('insertImage',{paragraphId,offset,width,height,fileName,mimeType:'image/png',base64:readFileSync(join(source,fileName)).toString('base64')});
for(const mode of ['contents','window']){
  select('WC-065','D011',mode,(s,w)=>{
    const word='OperatingLogWithoutBreaks'.repeat(6),t=make(s,word+'\tImage\tGate\nDelta\tPrivate\tLast');
    setup(s,tbl('setTableProperties',t,{properties:{indent:18}}));
    setup(s,picture(cell(t,0,1).blocks[0].id,0,36,28));
    const command=tbl('autoFitTable',t,{mode,measuredColumns:[150,110,120]});
    setup(s,{...command,mode:mode==='contents'?'window':'contents'});
    return {command,invalid:bad(command,{...command,mode:'invalid'}),read:scan(0,[[0,0],[0,1],[0,2]]),verify(a,b){
      const {header,selected}=b.value;
      assert.equal(header.layout,'autofit');assert.equal(header.indent,18);
      assert.equal(header.width.type,mode==='contents'?'auto':'percent');
      if(mode==='window'){assert.equal(header.width.value,100);assert.equal(selected.reduce((n,c)=>n+Math.round(c.width.value*50),0),5000)}
      assert.deepEqual(rows(tab(a.w)),rows(tab(b.w)));
      const item=cell(tab(b.w),0,1).blocks[0].runs.find(r=>r.image).image;
      return {mode,width:header.width,cellWidths:selected.map(c=>c.width),indent:header.indent,image:[item.width,item.height]};
    }};
  });
}
