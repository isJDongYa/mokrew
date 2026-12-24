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
import {test} from 'node:test';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import { documentCheck, installed } from '../document-check.mjs';
const { RunningTree } = await installed('tree/dist/startup.js');
import {createEmptyXlsxDocumentSession as blank,createXlsxDocumentSession as open} from '../xlsx-session.mjs';

const first='workbook:sheet:1',second='workbook:sheet:2',file='protection.xlsx';
const final=flag=>({kind:'workbook.setFinal',final:flag});
const structure=flag=>({kind:'workbook.setSecurity',lockStructure:flag});
const sheet=protection=>({kind:'sheet.setProtection',sheetId:first,protection});
const set=(cell,value,id=first)=>({kind:'sheet.setCell',sheet:id,cell,value});
const style=(range,value)=>({kind:'sheet.setRangeStyle',sheetId:first,range,style:value});
const batch=(...commands)=>({kind:'document.batch',commands});
const rename={kind:'workbook.renameSheet',sheetId:second,name:'New name'};
const options={sheet:true,formatCells:false,objects:true,formatColumns:true,sort:true};
const verifier={kind:'modern',algorithm:'SHA-512',hash:Buffer.alloc(64,91).toString('base64'),
  salt:Buffer.alloc(16,18).toString('base64'),spinCount:8192};
const restricted='private-test-descriptor';
const ranges={kind:'sheet.setProtectedRanges',sheetId:first,ranges:[
  {name:'Entry',ranges:['B2:B3','D5']},
  {name:'Restricted',ranges:['C2:C4'],verifier},
  {name:'Directory',ranges:['E2','F2'],securityDescriptors:[restricted]},
]};
const checkPrivate=value=>{
  const json=JSON.stringify(value);
  for(const token of ['verifier','securitydescriptor','spincount','hashvalue','saltvalue',restricted,verifier.salt,verifier.hash]){
    assert.ok(!json.toLowerCase().includes(token.toLowerCase()),'private protection field in Agent view');
  }
};
const view=(s,selector)=>{
  const result=s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
  checkPrivate(result);return result;
};
const overview=s=>view(s,{scope:'overview'});
const cell=(s,cell,sheetId=first)=>view(s,{scope:'cell',sheetId,cell}).cell;
const details=(s,cell)=>view(s,{scope:'details',sheetId:first,cell});
const summary=(s,offset=0,limit=100)=>view(s,{scope:'sheet',sheetId:first,offset,limit});
const pre=(s,commandKind,parameters,sheetId=first)=>view(s,{scope:'availability',commandKind,sheetId,...(parameters&&{parameters})});
const plan=(s,cell,sheetId=first)=>pre(s,'sheet.setCell',{cell,value:1},sheetId);
const status=s=>({state:s.state(),audit:s.auditTrail(),history:s.historyInfo()});
function unchanged(s,fn){
  const original=s.ast(),before=status(s),bytes=s.serialize();
  fn();assert.equal(s.ast(),original);assert.deepEqual(status(s),before);assert.deepEqual(s.serialize(),bytes);
}
const deny=(s,command,code='XLSX_PROTECTED')=>unchanged(s,()=>assert.throws(()=>s.apply(command),{code}));
function saved(s,verify){
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const next=open(file,bytes,{preview:false});
    try{assert.deepEqual(next.ast().parseDiagnostics,[]);verify(next,unzipSync(bytes))}finally{next.close()}
  }
}
function seeded(conformance='transitional'){
  const s=blank(file,{preview:false});
  s.apply({kind:'document.setConformance',conformance});
  s.apply({kind:'workbook.addSheet',name:'Other'});
  s.apply(batch(set('A1','locked'),set('B2',2),set('C2',3)));
  return s;
}
test('C-055 structure locks worksheet operations, ordinary cells and independent protection changes still work',()=>{
  const s=seeded();
  try{
    s.apply(structure(true));
    const check=doc=>{
      assert.deepEqual(overview(doc).protection,{lockStructure:true,lockWindows:false,lockRevision:false});
      assert.equal(overview(doc).final,false);assert.equal(summary(doc).sheet.protected,undefined);
      for(const command of [rename,{kind:'workbook.addSheet',name:'No'},
        {kind:'workbook.deleteSheet',sheetId:second},{kind:'workbook.moveSheet',sheetId:second,position:0},
        {kind:'workbook.setSheetState',sheetId:second,state:'hidden'}]){
        assert.equal(pre(doc,command.kind).code,'XLSX_PROTECTED');
        deny(doc,command);
      }
      assert.equal(plan(doc,'A1').status,'available');
      doc.apply(set('A1','changed'));assert.equal(cell(doc,'A1').value,'changed');
      assert.ok(doc.undo());assert.equal(cell(doc,'A1').value,'locked');
    };
    check(s);saved(s,check);
    assert.ok(s.undo());assert.equal(overview(s).protection.lockStructure,false);
    assert.ok(s.redo());s.apply(structure(false));s.apply(rename);
    assert.equal(overview(s).items[1].name,'New name');
  }finally{s.close()}
});
for(const conformance of ['strict','transitional'])test('C-055 paged allowed areas, flags, inherited and range protection, '+conformance,()=>{
  const s=seeded(conformance);
  try{
    s.apply(style('G1',{protection:{locked:false}}));
    s.apply({kind:'sheet.setColumnProperties',sheetId:first,min:8,max:8,styleIndex:cell(s,'G1').styleIndex});
    s.apply(ranges);
    assert.equal(summary(s).sheet.protected,undefined);
    assert.equal(plan(s,'C2').status,'available');
    s.apply(sheet(options));
    const check=doc=>{
      unchanged(doc,()=>{
        const firstPage=summary(doc,0,2),more=summary(doc,firstPage.nextOffset,2),end=summary(doc,more.nextOffset,2);
        assert.equal(firstPage.sheet.protected,true);assert.equal(firstPage.counts.protectedRanges,3);
        assert.equal(firstPage.protection.formatCells,false);assert.equal(firstPage.protection.formatColumns,true);
        assert.equal(firstPage.nextOffset,2);assert.equal(more.nextOffset,4);
        assert.equal(end.protectedRanges.nextOffset,undefined);
        const all=[firstPage,more,end].flatMap(p=>p.protectedRanges.items);
        assert.deepEqual(all.map(r=>[r.name,r.reference,r.requiresAuthorization]),[
          ['Entry','B2:B3',false],['Entry','D5',false],['Restricted','C2:C4',true],['Directory','E2',true],['Directory','F2',true],
        ]);
        assert.equal(overview(doc).protection.lockStructure,false);
        assert.notEqual(pre(doc,'sheet.setRangeStyle').status,'protected');
        assert.equal(pre(doc,'sheet.setColumnProperties').code,'XLSX_PROTECTED');
        assert.notEqual(pre(doc,'sheet.setPrintSettings').status,'protected');
      });
      for(const ref of ['A1','C2','C4','E2','F2','Z99']){
        assert.equal(details(doc,ref).protectedCell,true);assert.equal(cell(doc,ref).availability,'protected');
        const denied=plan(doc,ref);assert.equal(denied.code,'XLSX_PROTECTED');assert.equal(denied.precondition,undefined);
        deny(doc,set(ref,'blocked'));
      }
      for(const ref of ['B2','B3','D5','G1','H99']){
        assert.equal(details(doc,ref).protectedCell,false);assert.equal(cell(doc,ref).protectedCell,false);
        assert.equal(plan(doc,ref).status,'available');
        doc.apply(set(ref,44));assert.equal(cell(doc,ref).value,44);assert.ok(doc.undo());
      }
      doc.apply(set('A1',99,second));assert.equal(cell(doc,'A1',second).value,99);assert.ok(doc.undo());
      doc.apply(style('A1',{numberFormat:'0.00'}));assert.ok(doc.undo());
      deny(doc,style('A1',{protection:{locked:false}}));
      deny(doc,{...ranges,ranges:null});
      deny(doc,{kind:'sheet.setRange',sheet:first,startCell:'B2',values:[[12,13]]});
      deny(doc,batch(set('B2',33),set('C2',44)));assert.equal(cell(doc,'B2').value,2);
    };
    check(s);saved(s,(doc,parts)=>{
      const xml=Buffer.from(parts['xl/worksheets/sheet1.xml']).toString();
      assert.ok(xml.includes(verifier.hash)&&xml.includes(restricted));check(doc);
    });
    assert.ok(s.undo());assert.equal(cell(s,'C2').protectedCell,false);assert.ok(s.redo());
    s.apply(sheet(null));s.apply({...ranges,ranges:null});assert.equal(summary(s).protectedRanges.items.length,0);
    s.apply(set('C2',10));assert.equal(cell(s,'C2').value,10);
  }finally{s.close()}
});
test('C-055 final takes precedence over an unlocked cell and an allowed area, including unsaved and reopened workbooks',()=>{
  const s=seeded();
  try{
    s.apply(ranges);s.apply(sheet(options));s.apply(structure(true));s.apply(final(true));
    const check=doc=>{
      assert.equal(overview(doc).final,true);assert.equal(overview(doc).protection.lockStructure,true);
      for(const ref of ['B2','A1','D5']){
        assert.equal(cell(doc,ref).availability,'final');assert.equal(details(doc,ref).availability,'final');
        assert.equal(cell(doc,ref).protectedCell,ref==='A1');
        const denied=plan(doc,ref);assert.equal(denied.code,'XLSX_FINAL');assert.equal(denied.precondition,undefined);
        deny(doc,set(ref,7),'XLSX_FINAL');
      }
      assert.equal(plan(doc,'A1',second).code,'XLSX_FINAL');
      deny(doc,set('A1',13,second),'XLSX_FINAL');deny(doc,structure(false),'XLSX_FINAL');deny(doc,sheet(null),'XLSX_FINAL');
      assert.equal(pre(doc,'workbook.setFinal').status,'requires-command-check');
      doc.apply(final(false));assert.equal(overview(doc).final,false);assert.equal(cell(doc,'A1').availability,'protected');
      assert.equal(plan(doc,'B2').status,'available');deny(doc,rename);
      assert.ok(doc.undo());assert.equal(overview(doc).final,true);
    };
    check(s);saved(s,(doc,parts)=>{
      assert.match(Buffer.from(parts['docProps/custom.xml']).toString(),/_MarkAsFinal/u);
      check(doc);
    });
    assert.ok(s.undo());assert.equal(overview(s).final,false);assert.ok(s.redo());assert.equal(overview(s).final,true);
    s.apply(final(false));s.apply(set('B2',90));
    saved(s,doc=>{assert.equal(overview(doc).final,false);assert.equal(cell(doc,'B2').value,90);deny(doc,set('A1',23))});
    deny(s,batch(final(true),set('B2',10)),'XLSX_FINAL');
  }finally{s.close()}
});
test('C-055 verifier-protected workbook and worksheet reject removal and never expose authentication material',()=>{
  const s=seeded();
  try{
    s.apply(ranges);
    s.apply(sheet({...options,verifier}));
    s.apply({...structure(true),lockWindows:true,lockRevision:true,workbookVerifier:verifier,revisionsVerifier:verifier});
    const check=doc=>{
      assert.deepEqual(overview(doc).protection,{lockStructure:true,lockWindows:true,lockRevision:true});
      assert.equal(summary(doc).protection.sheet,true);assert.ok(details(doc,'C2').protectedCell);
      for(const command of [sheet(null),structure(false),{kind:'workbook.setSecurity',lockRevision:false}])deny(doc,command);
      doc.apply(set('B2',15));assert.equal(cell(doc,'B2').value,15);assert.ok(doc.undo());
    };
    check(s);saved(s,check);
  }finally{s.close()}
});
for(const [field,change,ref] of [
  ['insertRows',{beforeRow:2},'B3'],['deleteRows',{startRow:1},'B1'],
  ['insertColumns',{beforeColumn:2},'C2'],['deleteColumns',{startColumn:1},'A2'],
])test('C-055 '+field+' independently honors its own allowed and denied flags',()=>{
  const s=seeded();
  const command={kind:'sheet.'+field,sheetId:first,count:1,...change};
  try{
    s.apply(sheet({sheet:true,[field]:true}));
    assert.equal(pre(s,command.kind).code,'XLSX_PROTECTED');deny(s,command);
    s.apply(sheet(null));s.apply(sheet({sheet:true,[field]:false}));
    assert.equal(pre(s,command.kind).status,'requires-command-check');
    s.apply(command);
    const check=doc=>{
      assert.equal(summary(doc).protection[field],false);
      assert.equal(cell(doc,ref).value,2);deny(doc,set(ref,88));
    };
    check(s);saved(s,check);
    assert.ok(s.undo());assert.equal(cell(s,'B2').value,2);
  }finally{s.close()}
});
test('C-055 insertHyperlinks allows only the link, object edits stay separate from cell content',()=>{
  const s=seeded();
  const link={kind:'sheet.setHyperlink',sheetId:first,location:'Other!B2',range:'A1'};
  const shape={kind:'sheet.addShape',sheetId:first,geometry:'rect',name:'Box',text:'Hello',
    anchor:{kind:'oneCell',from:{row:4,column:2},width:90,height:32}};
  try{
    s.apply(sheet({sheet:true,objects:true,insertHyperlinks:true}));
    for(const op of [link,shape]){assert.equal(pre(s,op.kind).code,'XLSX_PROTECTED');deny(s,op)}
    s.apply(sheet(null));s.apply(sheet({sheet:true,objects:true,insertHyperlinks:false}));
    assert.equal(pre(s,link.kind).status,'requires-command-check');
    s.apply(link);assert.equal(s.ast().worksheets.get(first).hyperlinks[0].location,'Other!B2');
    deny(s,shape);deny(s,set('A1',17));
    deny(s,{kind:'sheet.deleteHyperlink',sheetId:first,range:'A1'});
    s.apply(sheet(null));s.apply(sheet({sheet:true,objects:false,insertHyperlinks:true}));
    assert.equal(pre(s,shape.kind).status,'requires-command-check');
    deny(s,{...link,range:'B2'});deny(s,{kind:'sheet.insertCellImage',sheetId:first,cell:'A1'});
    deny(s,batch(shape,set('A1',11)));
    s.apply(shape);
    const id=s.ast().worksheets.get(first).drawings[0].id;
    const edit={kind:'sheet.setDrawingAlternativeText',sheetId:first,drawingId:id,alt:'New description'};
    s.apply(edit);
    const check=doc=>{
      const model=doc.ast().worksheets.get(first);
      assert.equal(model.drawings.length,1);assert.equal(model.drawings[0].alt,'New description');
      assert.equal(model.hyperlinks[0].location,'Other!B2');
      assert.equal(cell(doc,'A1').value,'locked');deny(doc,set('A1',16));
    };
    check(s);saved(s,check);
    s.apply(sheet(null));s.apply(sheet({sheet:true,objects:true}));
    deny(s,{...edit,alt:'No'});deny(s,{kind:'sheet.deleteDrawing',sheetId:first,drawingId:id});
    assert.ok(s.undo());assert.ok(s.undo());
    s.apply({kind:'sheet.deleteDrawing',sheetId:first,drawingId:id});
    assert.equal(s.ast().worksheets.get(first).drawings.length,0);
  }finally{s.close()}
});
test('C-055 in-cell checkbox uses the cell lock separately from floating objects',()=>{
  const s=seeded();
  const change=(cell,checked)=>({kind:'sheet.setCellCheckbox',sheetId:first,cell,checked});
  const availability=cell=>pre(s,'sheet.setCellCheckbox',{cell});
  try{
    s.apply(change('D5',false));s.apply(change('C5',false));
    s.apply(ranges);s.apply(sheet({sheet:true,objects:false}));
    assert.equal(availability('D5').status,'requires-command-check');
    s.apply(change('D5',true));assert.equal(cell(s,'D5').value,true);
    for(const ref of ['C5','B3']){
      assert.equal(availability(ref).code,'XLSX_PROTECTED');deny(s,change(ref,true));
    }
    deny(s,{kind:'sheet.setCellCheckbox',sheetId:first,cell:'D5',remove:true});
    saved(s,doc=>assert.equal(cell(doc,'D5').value,true));
  }finally{s.close()}
});
test('C-055 pivotTables permits native operations only when each actual output cell is writable',()=>{
  const s=seeded();
  const create={kind:'sheet.createPivotTable',sheetId:first,sourceSheetId:second,range:'A1:B3',
    destination:'F1',rowField:0,valueField:1,subtotal:'sum',name:'Cost'};
  const allow={...ranges,ranges:[{name:'Report',ranges:['F1:G4']}]};
  const pivot=doc=>doc.ast().workbook.advancedData.pivotTables[0];
  try{
    s.apply({kind:'sheet.setRange',sheet:second,startCell:'A1',values:[['Name','Amount'],['X',10],['Y',15]]});
    s.apply(allow);s.apply(sheet({sheet:true,pivotTables:true}));
    assert.equal(pre(s,create.kind).code,'XLSX_PROTECTED');deny(s,create);
    s.apply(sheet(null));s.apply(sheet({sheet:true,pivotTables:false}));
    assert.equal(pre(s,create.kind).status,'requires-command-check');
    deny(s,{...create,destination:'F2'});
    s.apply(create);assert.equal(cell(s,'G4').value,25);
    const edit={kind:'sheet.setPivotOptions',sheetId:first,pivotId:pivot(s).id,name:'Revised'};
    s.apply(edit);assert.equal(pivot(s).name,'Revised');
    const check=doc=>{
      assert.equal(summary(doc).protection.pivotTables,false);assert.equal(pivot(doc).name,'Revised');
      assert.equal(cell(doc,'G4').value,25);deny(doc,set('A1',18));
    };
    check(s);saved(s,check);
    s.apply(sheet(null));s.apply({...ranges,ranges:null});s.apply(sheet({sheet:true,pivotTables:false}));
    deny(s,{...edit,remove:true});assert.equal(cell(s,'G4').value,25);
    s.apply(sheet(null));s.apply(sheet({sheet:true,pivotTables:true}));deny(s,{...edit,name:'No'});
  }finally{s.close()}
});
test('C-055 shared PivotTable refresh requires both reports to accept every write',()=>{
  const name='xlsx-117-shared-harbor-pivot.xlsx';
  const s=open(name,readFileSync(join(documentCheck('xlsx', 'protection-access').fixtures, name)),{preview:false});
  const third='workbook:sheet:3';
  const protect=(sheetId,pivotTables)=>({...sheet({sheet:true,pivotTables}),sheetId});
  const area=(sheetId,range)=>({...ranges,sheetId,ranges:[{name:'Report',ranges:[range]}]});
  const totals=doc=>[second,third].map(id=>cell(doc,'B6',id).value);
  try{
    const pivotId=s.ast().workbook.advancedData.pivotTables.find(p=>p.name==='PortTotals').id;
    const refresh={kind:'sheet.refreshPivotCache',sheetId:second,pivotId};
    s.apply(set('D2',70));assert.deepEqual(totals(s),[210,210]);
    s.apply(area(second,'A3:B6'));s.apply(protect(second,false));
    s.apply(area(third,'A3:B5'));s.apply(protect(third,true));
    deny(s,refresh);assert.deepEqual(totals(s),[210,210]);
    s.apply({...sheet(null),sheetId:third});s.apply(protect(third,false));
    deny(s,refresh);assert.deepEqual(totals(s),[210,210]);
    s.apply({...sheet(null),sheetId:third});s.apply(area(third,'A3:B6'));s.apply(protect(third,false));
    s.apply(refresh);assert.deepEqual(totals(s),[270,270]);
    saved(s,doc=>assert.deepEqual(totals(doc),[270,270]));
    assert.ok(s.undo());assert.deepEqual(totals(s),[210,210]);
  }finally{s.close()}
});
test('C-055 Agent reads live access and paged ranges, edits, undoes, redoes, saves and reopens',async()=>{
  const temp=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-protection-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  let runtime;
  try{
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(temp,'Home');
    const project=join(temp,'Project'),path=join(project,file);
    mkdirSync(project);
    const s=seeded();
    try{writeFileSync(path,s.serialize())}finally{s.close()}
    const original=readFileSync(path);
    runtime=new RunningTree(join(temp,'runtime'));
    const {id:workspace}=await runtime.dispatch('workspace.add',{name:'Protection',path:project});
    const openFile=()=>runtime.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
      if(!result.ok)throw new Error(result.text);
      return JSON.parse(result.text);
    };
    const read=async xlsx=>{
      const out=await tool('document_read',{xlsx});
      assert.equal(out.content.kind,'xlsx.ast-selection');checkPrivate(out.content.xlsx);return out;
    };
    const info=()=>read({scope:'overview'});
    const inspect=async selector=>(await read(selector)).content.xlsx;
    const edit=async command=>tool('document_edit',{revision:(await info()).document.revision,command});
    const history=async direction=>tool('document_edit',{revision:(await info()).document.revision,direction});
    const block=async(command,pattern)=>{
      const before=(await info()).document;
      await assert.rejects(edit(command),pattern);assert.equal((await info()).document.revision,before.revision);
    };
    const readRanges=async()=>{
      const query={scope:'sheet',sheetId:first,limit:2};
      const a=await inspect(query);assert.ok(a.nextCursor);
      const b=await inspect({...query,cursor:a.nextCursor});assert.ok(b.nextCursor);
      const c=await inspect({...query,cursor:b.nextCursor});assert.equal(c.nextCursor,undefined);
      assert.deepEqual([a,b,c].flatMap(p=>p.protectedRanges.items.map(r=>[r.reference,r.requiresAuthorization])),
        [['B2:B3',false],['D5',false],['C2:C4',true],['E2',true],['F2',true]]);
      assert.equal(a.protection.formatCells,false);
    };
    const get=async cell=>(await inspect({scope:'cell',sheetId:first,cell})).cell;
    const checkFinal=async()=>{
      const book=(await info()).content.xlsx;
      assert.equal(book.final,true);assert.equal(book.protection.lockStructure,true);
      assert.equal((await get('B2')).availability,'final');
      const plan=await inspect({scope:'availability',sheetId:first,commandKind:'sheet.setCell',parameters:{cell:'B2',value:5}});
      assert.equal(plan.code,'XLSX_FINAL');assert.equal(plan.precondition,undefined);
      await block(set('B2',82),/定稿/u);await block(structure(false),/定稿/u);
    };
    await edit(structure(true));await block(rename,/结构受保护/u);
    await edit(ranges);await edit(sheet(options));await readRanges();
    await block(set('C2',22),/已锁定/u);
    await edit(set('B2',22));assert.equal((await get('B2')).value,22);
    await edit(set('C2',33,second));await edit(final(true));await checkFinal();
    await history('undo');assert.equal((await info()).content.xlsx.final,false);
    await history('redo');await checkFinal();
    assert.deepEqual(readFileSync(path),original);
    await tool('document_save',{});await runtime.dispatch('document.discard',{id});
    ({id}=await openFile());await checkFinal();await readRanges();
    assert.equal((await get('B2')).value,22);
    assert.equal((await inspect({scope:'cell',sheetId:second,cell:'C2'})).cell.value,33);
    await edit(final(false));await edit(set('B2',44));await block(set('C2',55),/已锁定/u);
    await edit(sheet(null));await edit(structure(false));await edit(rename);await edit(set('C2',55));
    assert.equal((await get('C2')).value,55);
  }finally{
    if(runtime)await runtime.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(temp,{recursive:true,force:true,maxRetries:3});
  }
});

test('U-H13 existing AutoFilter criteria remain usable without granting new filter ranges or sorting locked records',()=>{
  const doc=seeded();
  const filter={kind:'sheet.setAutoFilter',sheetId:first,filter:{reference:'A1:C3',columns:[]}};
  const choose={kind:'sheet.setAutoFilterColumn',sheetId:first,reference:'A1:C3',columnId:0,
    criteria:{kind:'values',values:['Blue']}};
  const sort={kind:'sheet.sortRange',sheetId:first,range:'A1:C3',hasHeader:true,keys:[{column:2,order:'descending'}]};
  try{
    doc.apply(batch(set('B1','Qty'),set('C1','Item'),set('A2','Blue'),set('A3','Red'),set('B3',8)));
    doc.apply(filter);
    doc.apply(sheet({sheet:true,sort:true,autoFilter:true}));
    for(const command of [filter,choose,sort])deny(doc,command);
    doc.apply(sheet(null));
    doc.apply({kind:'sheet.setProtectedRanges',sheetId:first,ranges:[{name:'Allowed',ranges:['A2:B3']}]});
    doc.apply(sheet({sheet:true,sort:false,autoFilter:false}));
    for(const command of [sort,{...filter,filter:null},{...choose,reference:'A1:B3'}])deny(doc,command);
    doc.apply(choose);
    saved(doc,reopened=>{
      const tab=reopened.ast().worksheets.get(first);
      assert.equal(tab.autoFilter.reference,'A1:C3');
      assert.deepEqual(tab.autoFilter.columns[0].criteria.values,['Blue']);
      assert.equal(cell(reopened,'B2').value,2);
      deny(reopened,sort);
    });
    doc.apply({...choose,criteria:null,clearFilteredRows:true});
    doc.apply(sheet(null));
    doc.apply({kind:'sheet.setProtectedRanges',sheetId:first,ranges:[{name:'Allowed',ranges:['A2:C3']}]});
    doc.apply(sheet({sheet:true,sort:false,autoFilter:true}));
    deny(doc,choose);
    doc.apply(sort);
    assert.equal(cell(doc,'B1').value,'Qty');
    assert.equal(cell(doc,'B2').value,8);
    assert.equal(cell(doc,'B3').value,2);
  }finally{doc.close()}
});
