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
import {createHash} from 'node:crypto';
import {strToU8,strFromU8,zipSync,unzipSync} from 'fflate';
import {chartLayer,layer,point} from './docx-checks/drawing/chart-user-shapes.mjs';

export {layer};
export const book=['docx-45-pressure-trends-during-drawdown.docx'];
export const sampleHash='7979e6e6903c49e38761bc29c2990f0f23ddc0bc81c1d067f3f9b293dfed4608';
export const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
export const chart=w=>w.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='11').image.chart;
export const overlay=model=>model.userShapes.members;
export const grid=model=>overlay(model).find(m=>m.id==='47').table;
export const anchor=object=>'<cdr:relSizeAnchor>'+point('from',0.2,0.5)+point('to',0.9,0.9)+object+'</cdr:relSizeAnchor>';
export const verifyPart=(before,after)=>{
  const a=unzipSync(before),b=unzipSync(after);
  assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
  assert.deepEqual(Object.keys(a).filter(k=>digest(a[k])!==digest(b[k])),[layer]);
  return {input:digest(before),output:digest(after),layer:digest(b[layer])};
};
const ext=(row,id)=>'<a:extLst><a:ext uri="'+(row?'{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}':'{9D8B030D-6E8A-4147-A177-3AD203B41FA5}')+
  '"><key:'+(row?'rowId':'colId')+' xmlns:key="http://schemas.microsoft.com/office/drawing/2014/main" val="'+id+'"/></a:ext></a:extLst>';
const column=id=>'<a:gridCol w="620001">'+ext(false,id)+'</a:gridCol>';
const row=(id,items)=>'<a:tr h="280001">'+items.map(text=>'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>'+
  text+'</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>').join('')+ext(true,id)+'</a:tr>';
export const initial={
  columns:[0,4294967295].map(id=>({id,width:620001})),
  rows:[[30,'North','14'],[12,'East','11'],[1,'West','27']].map(([id,...cells])=>({id,height:280001,cells})),
};
export function tableCopy(input,alter=xml=>xml){
  assert.equal(digest(input),sampleHash);
  const {setup,main}=chartLayer(input);
  const data='<cdr:graphicFrame><cdr:nvGraphicFramePr><cdr:cNvPr id="47" name="Zones"/><cdr:cNvGraphicFramePr/></cdr:nvGraphicFramePr>'+
    '<cdr:xfrm/><a:graphic><a:graphicData uri="'+main.replace(/main$/u,'table')+'"><a:tbl><a:tblPr/><a:tblGrid>'+
    initial.columns.map(c=>column(c.id)).join('')+'</a:tblGrid>'+initial.rows.map(r=>row(r.id,r.cells)).join('')+'</a:tbl></a:graphicData></a:graphic></cdr:graphicFrame>';
  const current=strFromU8(setup[layer]);
  setup[layer]=strToU8(current.replace('</c:userShapes>',anchor(alter(data))+'</c:userShapes>'));
  return zipSync(setup);
}
export const edit=(operation,targetId)=>({kind:'word.updateChart',drawingId:'11',userShape:{id:'47',expectedName:'Zones',table:{operation,targetId}}});
export function checkTable(a,b,operation,targetId){
  assert.equal(new Set([...b.columns,...b.rows].map(e=>e.id)).size,b.columns.length+b.rows.length);
  const expected=structuredClone(a);
  const inserted=(prev,next)=>{
    const ids=new Set(prev.map(item=>item.id));
    const fresh=next.filter(item=>!ids.has(item.id));assert.equal(fresh.length,1);return fresh[0].id;
  };
  if(operation==='insertColumn'){
    const i=a.columns.findIndex(c=>c.id===targetId);
    const half=Math.floor(a.columns[i].width/2);
    expected.columns[i].width-=half;
    expected.columns.splice(i+1,0,{id:inserted(a.columns,b.columns),width:half});
    for(const r of expected.rows)r.cells.splice(i+1,0,'');
  }else{
    const i=a.rows.findIndex(r=>r.id===targetId);
    if(operation==='copyRow'){
      const height=Math.floor(a.rows[i].height/2);
      expected.rows[i].height-=height;
      expected.rows.splice(i+1,0,{id:inserted(a.rows,b.rows),cells:a.rows[i].cells,height});
    }else{
      const delta=operation==='moveRowUp'?-1:1;
      expected.rows.splice(i+delta,0,...expected.rows.splice(i,1));
    }
  }
  assert.deepEqual(b,expected);
}
