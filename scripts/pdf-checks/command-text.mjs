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
import {commands} from './support/commands.mjs';
import {sample,save,sha} from './support/runtime.mjs';

const runs=async query=>(await query('text',{page:1,order:'drawing',glyphDetails:true,fontDiagnostics:true})).items;
const capture=async query=>({text:(await runs(query)).map(r=>({
  text:r.text,x:r.x,y:r.y,font:r.fontName,size:r.fontSize,color:r.style?.color,width:r.width,
  origins:r.glyphs.map(g=>g.origin),resource:r.fontDiagnostics?.fontResource,hash:r.fontDiagnostics?.sha256
}))});
const command=(match,operation,options)=>async(_,ctx)=>{
  const line=(await runs(ctx.query)).find(r=>r.text===match);
  assert.ok(line.editTarget);
  return {operation,pageNumber:1,target:line.editTarget,...options};
};
const replacement=command('UPPER RED TIDE LOWER','replaceText',{
  replacements:[{start:6,end:9,text:'BLUE'}],flow:'inline'
});
const block=command('WATCH REPORT','reflowTextBlock',{start:0,end:12,
  layout:{text:'WATCH REPORT\nARRIVAL',width:114,height:96,indent:0,align:'left',lineHeight:24}});
async function amount(_,ctx){
  const r=(await ctx.query('tables',{page:1,tableRow:2,tableColumn:3})).items[0];
  assert.equal(r.text,'(42.50)');
  const {documentId,revision}=r.parts[0].selection;
  return {operation:'replaceTableCellText',pageNumber:1,documentId,revision,tableId:r.table,
    tableRow:2,tableColumn:3,confirmInferred:true,text:'(41.25)'};
}
const cases=[
  {id:'001',file:'A',edit:{operation:'appendText',pageNumber:1,x:38,y:81,fontSize:14,text:'NOTE'},
    async verify(a,b,{query}) {
      const note=a.text.find(x=>x.text==='NOTE');
      assert.ok(note.resource);
      assert.deepEqual([note.x,note.y,note.size],[38,81,14]);
      assert.deepEqual(a.text.filter(x=>x!==note),b.text);
      assert.equal((await query('search',{query:'NOTE'})).items.length,1);
      assert.ok(a.pages[0].operations.length>b.pages[0].operations.length);
    }},
  {id:'002',file:50,edit:replacement,async reject(_,ctx){
    const plan=await replacement(_,ctx);
    return [[{...plan,flow:'preserve-position'},/相邻文字/],
      [{...plan,replacements:undefined,start:6,end:9,text:'BLUE'},/replacements/]];
  },verify(a,b) {
    assert.deepEqual(a.pages[0].notes,b.pages[0].notes);
    assert.deepEqual(a.pages.slice(1),b.pages.slice(1));
    assert.deepEqual(a.text[0],b.text[0]);
    const row=a.text[1],old=b.text[1];
    assert.equal(row.text,'UPPER BLUE TIDE LOWER');
    assert.deepEqual(row.origins.slice(0,7),old.origins.slice(0,7));
    const delta=row.width-old.width;
    assert.ok(Math.abs(delta-7.014)<.001);
    row.origins.slice(10).forEach(([x,y],i)=>{
      const [a,b]=old.origins[9+i];
      assert.ok(Math.abs(x-a-delta)<.001 && y===b);
    });
  }},
  {id:'003',file:87,async edit(_,ctx){
    const file = process.env.MOKREW_TEST_PDF_LOCAL_FONT;
    const font = file ? readFileSync(file) : sample('font-87/MokrewLocalCjkTest-ee38813e.ttf');
    save('KM1-003-font',{font:sha(font),size:font.length});
    return command('LEFT RED TIDE RIGHT','replaceTextWithFont',{
      start:5,end:6,replacement:{fontBase64:font.toString('base64'),text:'K'}})(_,ctx);
  },async verify(a,b,{query,ast}) {
    assert.deepEqual(a.text.map(x=>x.text),['LEFT ','K','ED TIDE RIGHT','Unchanged footer']);
    assert.deepEqual(a.text[3],b.text[1]);
    assert.equal(a.text[0].resource,b.text[0].resource);
    assert.equal(a.text[2].resource,b.text[0].resource);
    assert.notEqual(a.text[1].resource,b.text[0].resource);
    assert.equal((await query('search',{query:'K'})).items.length,1);
    if(ast) {
      const fonts=[...ast.model.objects.values()].filter(r=>r.value?.entries?.FontFile2);
      assert.equal(fonts.length,1);
    }
  }},
  {id:'004',file:'K108',edit:block,async reject(_,ctx){
    const plan=await block(_,ctx);
    return [[{...plan,layout:{...plan.layout,height:18}},/未容纳/]];
  },verify(a,b) {
    assert.deepEqual(a.text.slice(1,4).map(r=>[r.text,r.x,r.y]),[['WATCH ',45,740],['REPORT',45,716],['ARRIVAL',45,692]]);
    assert.deepEqual(a.text[0],b.text[0]);
    assert.deepEqual(a.text.slice(4),b.text.slice(2));
    assert.deepEqual(a.pages.slice(1),b.pages.slice(1));
  }},
  {id:'006',file:'A',edit:command('Italic','setTextStyle',{start:0,end:6,style:{bold:true}}),verify(a,b){
    assert.equal(a.text[3].text,'Italic');
    assert.equal(a.text[3].font,'Times-BoldItalic');
    assert.equal(a.text[3].size,17);
    assert.deepEqual(a.text.filter((_,i)=>i!==3),b.text.filter((_,i)=>i!==3));
  }},
  {id:'008',file:'K113',edit:amount,async reject(_,ctx){
    const e=await amount(_,ctx);
    return [[{...e,confirmInferred:false},/确认/],[{...e,text:'1234567890123'},/边界|冲突/]];
  },async capture(query){
    const cells=(await query('tables',{page:1,limit:100})).items.map(c=>[c.table,c.rowIndex,c.columnIndex,c.text]);
    const paths=(await query('objects',{page:1,limit:100})).items.filter(o=>o.type==='path').map(o=>o.rect);
    return {cells,paths,...await capture(query)};
  },verify(a,b) {
    const old=b.cells.filter(c=>c[1]===2&&c[2]===3);
    assert.equal(old.length,1);
    assert.equal(old[0][3],'(42.50)');
    assert.deepEqual(a.cells,b.cells.map(c=>c===old[0]?[...c.slice(0,3),'(41.25)']:c));
    assert.deepEqual(a.paths,b.paths);
    assert.deepEqual(a.text.filter(r=>r.text!=='(41.25)'),b.text.filter(r=>r.text!=='(42.50)'));
  }}
];
commands('Native text ranges, embedded replacement, reflow and table edits',cases.map(c=>({capture,...c,id:'KM1-'+c.id})));
