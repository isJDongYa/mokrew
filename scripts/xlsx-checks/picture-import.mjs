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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {crc32,deflateSync} from 'node:zlib';
import {unzipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const { planPictureImport,planPictureExport,pictureRangeLabel } = await installed('growth.document.xlsx/dist/ui/sheet-picture-import.js');
const sheet='workbook:sheet:1',name='pictures.xlsx',zh=cn=>cn;
function png(r,g,b){
  function chunk(type,data){
    const bytes=Buffer.alloc(12+data.length);
    bytes.writeUInt32BE(data.length);bytes.write(type,4);data.copy(bytes,8);
    bytes.writeUInt32BE(crc32(bytes.subarray(4,-4)),bytes.length-4);return bytes;
  }
  return Buffer.concat([Buffer.from('89504e470d0a1a0a','hex'),chunk('IHDR',Buffer.from([0,0,0,1,0,0,0,1,8,2,0,0,0])),
    chunk('IDAT',deflateSync(Buffer.from([0,r,g,b]))),chunk('IEND',Buffer.alloc(0))]).toString('base64');
}
const files=[{name:'AZinc.png',mime:'image/png',base64:png(255,0,0)},{name:'AAlpha.png',mime:'image/png',base64:png(0,0,255)}];
const read=s=>fields=>s.readWorkbookView(fields);
const plan=(s,options,images=files)=>planPictureImport(read(s),sheet,images,{mode:'float',start:'B21',direction:'column',count:1,rowHeight:100,names:'right',match:'none',...options},zh);
const apply=(s,plan)=>s.apply({kind:'document.batch',commands:plan.commands});
const change=(s,kind,fields)=>s.apply({kind:'sheet.'+kind,sheetId:sheet,...fields});
const value=(s,cell)=>read(s)({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell?.value;
const model=s=>s.ast().worksheets.get(sheet);
const page=(s,source)=>planPictureExport(read(s),sheet,source,2,zh);
const cellImages=p=>p.page.cells.flatMap(row=>row.cells.filter(c=>c.cellImage).map(c=>[c.ref,c.cellImage.alt]));
function set(s,startCell,values){s.apply({kind:'sheet.setRange',sheet,startCell,values})}

test('V071 + V072 anchored floating pictures, ordered file names and two native cell images coexist across both save modes',async()=>{
  const s=blank(name);
  const floating=await plan(s);
  assert.deepEqual(floating.placements.map(p=>[p.cell,p.caption]),[['B21','C21'],['B22','C22']]);
  apply(s,floating);
  const embedded=await plan(s,{mode:'cell',direction:'row',start:'E21',names:'none'});
  apply(s,embedded);
  s.undo();assert.equal(model(s).drawings.length,2);assert.deepEqual(cellImages(await page(s,'E21:F21')),[]);s.redo();
  change(s,'setRowProperties',{row:21,height:120});
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes,archive=unzipSync(bytes);
    const drawing=Object.keys(archive).find(p=>/^xl\/drawings\/drawing\d+.xml$/u.test(p));
    assert.equal(Buffer.from(archive[drawing]).toString().match(/<(?:\w+:)?twoCellAnchor\b/gu)?.length,2);
    const saved=open(name,bytes);
    assert.deepEqual(model(saved).drawings.map(d=>[d.anchor.kind,d.anchor.from.row,d.anchor.from.column]),[['twoCell',21,2],['twoCell',22,2]]);
    assert.deepEqual(['C21','C22'].map(ref=>value(saved,ref)),['AZinc','AAlpha']);
    const view=await page(saved,'A21:F22');
    assert.deepEqual(view.page.cameraDrawings.map(d=>Math.round(d.height*3)),[480,400]);
    assert.deepEqual(cellImages(view),[['E21','AZinc'],['F21','AAlpha']]);
    const refs=model(saved).cells.filter(c=>c.metadata?.richValue).map(c=>c.metadata.richValue.index);
    assert.equal(new Set(refs).size,2);
    for(const c of view.page.cells.flatMap(row=>row.cells).filter(c=>c.cellImage)){
      const file=files.find(f=>f.name===c.cellImage.alt+'.png');
      assert.equal(Buffer.from(archive[c.cellImage.partPath]).toString('base64'),file.base64);
    }
    saved.close();
  }
  s.close();
});

test('V072 visible cell image follows its key during sorting, filtering and row height changes',async()=>{
  const s=blank(name);
  set(s,'A1',[['Key','Photos'],['AZinc',null],['AAlpha',null]]);
  const request={mode:'cell',names:'none',start:'B2',keys:'A2:A3',match:'exact'};
  const mapped=await plan(s,request,[files[1],files[0],{...files[0],name:'Missing.png'}]);
  assert.deepEqual(mapped.placements.map(p=>p.cell),['B3','B2']);
  assert.match(mapped.warnings.join(''),/Missing.png.*未找到/u);
  apply(s,mapped);
  change(s,'sortRange',{range:'A2:B3',keys:[{column:1,order:'ascending'}]});
  change(s,'setAutoFilterColumn',{reference:'A1:B3',columnId:0,criteria:{kind:'values',values:['AAlpha'],blank:false}});
  change(s,'setRowProperties',{row:2,height:75});
  const saved=open(name,s.save());
  assert.equal(value(saved,'A2'),'AAlpha');
  assert.equal(model(saved).rows.find(r=>r.index===3).hidden,true);
  const filtered=await page(saved,'A1:B3');
  assert.deepEqual(cellImages(filtered),[['B2','AAlpha']]);
  assert.equal(filtered.page.rows.find(r=>r.index===2).size,100);
  change(saved,'setAutoFilterColumn',{reference:'A1:B3',columnId:0,criteria:null});
  assert.deepEqual(cellImages(await page(saved,'A1:B3')),[['B2','AAlpha'],['B3','AZinc']]);
  saved.close();s.close();
});

test('V071/V072 grid spacing, target conflicts and ambiguous file names are reported before any edit',async()=>{
  const s=blank(name);
  set(s,'A1',[['AZinc-A'],['AZinc-B'],['AAlpha'],['AAlpha']]);
  const result=await plan(s,{start:'B1',match:'fuzzy',keys:'A1:A4'});
  assert.equal(result.warnings.length,2);assert.equal(result.commands.length,0);
  const across=await plan(s,{start:'B1',names:'left',direction:'row'});
  assert.deepEqual(across.placements.map(p=>p.cell),['B1','D1']);assert.deepEqual(across.occupied,['A1']);
  const grouped=await plan(s,{start:'A2',names:'none',count:2});
  assert.deepEqual(grouped.placements.map(p=>p.cell),['A2','B2']);
  await assert.rejects(plan(s,{start:'XFD1'}),/边界/u);
  await assert.rejects(plan(s,{rowHeight:401}),/行高/u);
  assert.equal(model(s).drawings.length,0);s.close();
});

test('V073 a whole-row selection is clipped to the used columns with its merge, borders, formatted number and ordered drawing layers',async()=>{
  const s=blank(name);
  set(s,'A4',[['before',null,null,null],['RV-2',null,17.6,'sample'],['after',null,null,null]]);
  change(s,'mergeCells',{range:'A5:B5'});
  change(s,'setRangeStyle',{range:'C5',style:{numberFormat:'0.00',border:{bottom:{style:'double'}}}});
  apply(s,await plan(s,{mode:'stack',start:'D5',names:'none',rowHeight:48}));
  const stamp=()=>read(s)({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:sheet},pinAst:true}).astStamp;const before=stamp();
  const cropped=await page(s,'5:5');
  assert.equal(cropped.area,'A5:D5');assert.equal(cropped.height,128);
  assert.deepEqual(cropped.page.rows.map(r=>r.index),[5]);
  assert.equal(cropped.page.merges.length,1);
  const num=cropped.page.cells[0].cells.find(c=>c.ref==='C5');
  assert.equal(num.value,'17.60');assert.match(JSON.stringify(num.style),/double/u);
  assert.deepEqual(cropped.page.cameraDrawings.map(d=>d.drawing.name),['AZinc.png','AAlpha.png']);
  assert.deepEqual((await page(s,'C:C')).page.columns.map(c=>c.index),[3]);
  assert.deepEqual(stamp(),before);s.close();
});

test('V073 full row and column captions match the exact exported band',async()=>{
  const s=blank(name);
  set(s,'A1',[[1,2,3,4],[5,6,7,8],[9,10,11,12]]);
  for(const [value,caption,area] of [
    ['A2:XFD3','2:3','A2:D3'],['B1:C1048576','B:C','B1:C3'],['C1:C1048576','C:C','C1:C3'],
    ['B2:C3','B2:C3','B2:C3'],['B3','B3','B3:B3'],
  ]){
    assert.equal(pictureRangeLabel(value),caption);
    assert.equal((await page(s,caption)).area,area);
  }
  s.close();
});
