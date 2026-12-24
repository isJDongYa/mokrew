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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { planSheetCopy,sheetCopyTools } = await installed('growth.document.xlsx/dist/ui/sheet-copy-tools.js');

const sheet='workbook:sheet:1',name='copy.xlsx',options={preview:false},zh=cn=>cn;
const read=s=>r=>s.readWorkbookView(r);
const set=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
const formula=(cell,text)=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
const style=(range,style)=>({kind:'sheet.setRangeStyle',sheetId:sheet,range,style});
const column=(column,width)=>({kind:'sheet.setColumnProperties',sheetId:sheet,min:column,max:column,width,bestFit:false});
const row=(row,height)=>({kind:'sheet.setRowProperties',sheetId:sheet,row,height});
const apply=(s,...commands)=>s.apply({kind:'document.batch',commands});
const view=s=>read(s)({view:'workbench'}).workbook.sheets[0];
const values=(s,refs)=>refs.split(' ').map(cell=>read(s)({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell?.value??null);
const at=(s,range)=>read(s)({view:'foreign-clipboard',sheet,range}).content.cells[0];
const plan=(s,request)=>planSheetCopy(read(s),sheet,{mode:'multi',ranges:['A2:B4'],target:'D16',...request},zh);
function fixture(){
  const s=blank(name,options);
  s.apply(set('A1',[['Key','Score','Color'],['K1',90,'Red'],['K2',80,'Blue'],['K3',80,'Red'],['K4',60,'Blue']]));
  return s;
}
function roundTrip(s,verify){
  verify(s);
  for(const mode of ['incremental','full']){
    const reloaded=open(name,s.compile({mode}).bytes,options);
    reloaded.apply({kind:'workbook.recalculate'});
    verify(reloaded);reloaded.close();
  }
  s.close();
}

test('V024 preserve spatial gaps, selection order, values and occupied targets across a single undo',async()=>{
  assert.deepEqual(sheetCopyTools({label:([cn])=>cn}).map(i=>i.label),['多区域复制','复制可见区域到','复制到并包含行高列宽']);
  const s=fixture();
  apply(s,...(await plan(s,{layer:'values'})).commands);
  const blocks=await plan(s,{ranges:['C2','A2'],target:'F27',layer:'values'});
  assert.deepEqual(blocks.preview,[['C2','1 × 1','H27'],['A2','1 × 1','F27']]);
  apply(s,...blocks.commands);
  s.undo();assert.deepEqual(values(s,'F27 G27 H27'),[null,null,null]);
  s.redo();assert.deepEqual(values(s,'F27 G27 H27'),['K1',null,'Red']);
  s.apply(set('G27',[['Reserved']]));
  const again=await plan(s,{ranges:['A2','C2'],target:'F27',layer:'values'});
  assert.deepEqual(again.occupied,['F27','H27']);
  assert.notEqual(again.expected.generation,blocks.expected.generation);
  apply(s,...again.commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'D16 E16 D17 E17 D18 E18 F27 G27 H27'),['K1',90,'K2',80,'K3',80,'K1','Reserved','Red']));
});

test('V024 overlapping destinations consume the original sources before overwriting',async()=>{
  const s=fixture();
  const transfer=await plan(s,{ranges:['A2','B2'],target:'B2',layer:'values'});
  assert.equal(transfer.overlap,true);
  assert.deepEqual(transfer.occupied.sort(),['B2','C2']);
  apply(s,...transfer.commands);
  assert.deepEqual(values(s,'A2 B2 C2'),['K1','K1',90]);
  s.undo();assert.deepEqual(values(s,'A2 B2 C2'),['K1',90,'Red']);
  await assert.rejects(plan(s,{ranges:['A2:B4','B3']}),/重叠/u);
  await assert.rejects(plan(s,{target:'XFD1'}),/范围/u);
  s.close();
});

test('V024 formula, value, format, mixed number format and all-except-border transfers preserve unrelated layers',async()=>{
  const s=fixture();
  apply(s,formula('D2','B2+1'),style('D2',{numberFormat:'0.00',font:{bold:true},border:{top:{style:'thin'}}}),
    set('F8',[[8],[9],[10],[11],[12],[13],[14]]),set('H8',[[800],[900],[1000],[1100],[1200],[1300],[1400]]),
    style('H8:H14',{numberFormat:'0.000',border:{bottom:{style:'double'}}}));
  for(const [i,layer] of ['all','formulas','values','formats','formula-number','value-number','except-borders'].entries()){
    const output=await plan(s,{ranges:['D2'],layer,target:'H'+(8+i)});
    apply(s,...output.commands);
  }
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'H8 H9 H10 H11 H12 H13 H14'),[9,10,91,1100,13,91,15]);
    const cells=Array.from({length:7},(_,i)=>at(saved,'H'+(8+i)));
    assert.deepEqual(cells.map(c=>c.formula),['F8+1','F9+1',undefined,undefined,'F12+1',undefined,'F14+1']);
    assert.deepEqual(cells.map(c=>c.style.numberFormat),['0.00','0.000','0.000','0.00','0.00','0.00','0.00']);
    assert.equal(cells[0].style.border.top.style,'thin');
    assert.equal(cells[6].style.border.bottom.style,'double');
    assert.notEqual(cells[6].style.border.top?.style,'thin');
    assert.equal(cells[6].style.font.bold,true);
    assert.notEqual(cells[4].style.font.bold,true);
  });
});

test('V024 comments copy retains authors, full note text and threaded conversation without replacing cell values',async()=>{
  const s=fixture();
  const note='Comment '.repeat(60);
  apply(s,{kind:'sheet.setComment',sheetId:sheet,cell:'A2',author:'Author',text:{kind:'plain',text:note}},
    {kind:'sheet.addThreadedComment',sheetId:sheet,cell:'B2',text:'Discussion',createdAt:'2026-12-02T12:15:00.000Z',
      author:{displayName:'Local',userId:'Local',providerId:'None'}},set('G8',[[1,2]]));
  const result=await plan(s,{ranges:['A2:B2'],target:'G8',layer:'comments'});
  apply(s,...result.commands);
  roundTrip(s,saved=>{
    const data=saved.ast().worksheets.get(sheet);
    const dest=data.comments.find(x=>x.reference==='G8');
    assert.equal(dest.author.name,'Author');assert.equal(dest.text.text,note);
    assert.equal(data.reviewConversations.find(x=>x.reference==='H8').messages[0].text,'Discussion');
    assert.deepEqual(values(saved,'G8 H8 A2 B2'),[1,2,'K1',90]);
  });
});

test('V024 validation and width copies leave data untouched, in-place value conversion is undoable',async()=>{
  const s=fixture();
  apply(s,{kind:'sheet.setDataValidation',sheetId:sheet,source:'base',type:'list',ranges:['A2'],formula1:'"Red,Blue"'},
    column(1,23),set('E12',[[123]]),formula('D2','B2+1'),formula('D4','A4&"!"'));
  for(const layer of ['widths','validation'])apply(s,...(await plan(s,{ranges:['A2'],target:'E12',layer})).commands);
  const result=await plan(s,{ranges:['D2','D4'],target:'',replace:true,layer:'values'});
  apply(s,...result.commands);
  assert.equal(at(s,'D2').formula,undefined);
  s.undo();assert.equal(at(s,'D2').formula,'B2+1');s.redo();
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'D2 D4 E12'),[91,'K3!',123]);
    const data=view(saved);assert.equal(data.layout.columns.find(c=>c.min<=5&&c.max>=5).width,23);
    assert.ok(data.dataValidations.some(rule=>rule.ranges.includes('E12')));
  });
});

test('V025 skip hidden and filtered rows and hidden columns, preserving hidden source values',async()=>{
  const s=fixture();
  const visible=(target,ranges=['A2:B5'])=>plan(s,{mode:'visible',ranges,target});
  apply(s,...(await visible('F16',['A2:B4'])).commands);
  s.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:3,hidden:true});
  apply(s,...(await visible('E18')).commands);
  assert.deepEqual(values(s,'E18 F18 E19 F19 E20 F20'),['K1',90,'K3',80,'K4',60]);
  s.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,reference:'A1:C5',columnId:2,criteria:{kind:'values',values:['Blue'],blank:false}});
  s.apply({kind:'sheet.setColumnProperties',sheetId:sheet,min:2,max:2,hidden:true});
  const result=await visible('J8',['A2:C5']);
  assert.deepEqual(result.preview,[['A5','1 × 1','J8'],['C5','1 × 1','K8']]);
  apply(s,...result.commands);
  await assert.rejects(visible('A2',['A2:C5']),/重叠/u);
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'J8 K8 L8 J9 A3 B3 A4 B4 F16 G16 F17 G17 G18'),['K4','Blue',null,null,'K2',80,'K3',80,'K1',90,'K2',80,80]);
  });
});

test('V026 copy custom row heights and column widths, restore all four original dimensions in one undo',async()=>{
  const s=fixture();
  apply(s,column(1,16.10577),column(2,21.10577),column(8,11),column(9,12),column(10,32),
    row(2,18),row(3,33),row(16,13),row(17,14),set('H16',[['Existing']]));
  const sizes=s=>{
    const layout=view(s).layout;
    return [...[8,9,10].map(index=>layout.columns.find(c=>c.min<=index&&c.max>=index).width),...[16,17].map(row=>layout.rows.find(r=>r.row===row).height)];
  };
  const result=await plan(s,{mode:'dimensions',ranges:['A2:B3'],target:'H16'});
  assert.deepEqual(result.occupied,['H16']);
  apply(s,...result.commands);
  s.undo();assert.deepEqual(sizes(s),[11,12,32,13,14]);assert.equal(at(s,'H16').display,'Existing');s.redo();
  roundTrip(s,saved=>{
    assert.deepEqual(sizes(saved),[16.10577,21.10577,32,18,33]);
    assert.deepEqual(values(saved,'H16 I16 H17 I17'),['K1',90,'K2',80]);
  });
});

test('whole-axis movement only enumerates affected cells and keeps overlap and formula dependencies',()=>{
  const transfer=(range,destinationCell)=>({kind:'sheet.moveRange',sourceSheetId:sheet,destinationSheetId:sheet,range,destinationCell});
  const s=blank(name,options);
  apply(s,set('D2',[[7,11,'replace']]),set('F7',[['clear']]),set('D1048576',[[17]]),formula('H1','D2+E2'));
  s.apply(transfer('D1:E1048576','E1'));
  const refs='D2 E2 F2 F7 D1048576 E1048576';
  const result=[null,7,11,null,null,17];
  assert.deepEqual(values(s,refs),result);
  s.undo();assert.deepEqual(values(s,refs),[7,11,'replace','clear',17,null]);
  s.redo();assert.deepEqual(values(s,refs),result);
  s.apply(transfer('A2:XFD2','A8'));
  s.apply({kind:'workbook.recalculate'});
  roundTrip(s,doc=>{
    assert.deepEqual(values(doc,refs+' E8 F8'),[null,null,null,null,null,17,7,11]);
    assert.equal(read(doc)({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:'H1'}}).xlsx.cell.formula.text,'E8+F8');
  });
});
