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
import {mkdirSync,mkdtempSync,readFileSync,readdirSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {unzipSync,strFromU8} from 'fflate';
import { installed } from '../document-check.mjs';
const { RunningTree } = await installed('tree/dist/startup.js');
import {createEmptyXlsxDocumentSession as blank} from '../xlsx-session.mjs';

const first='workbook:sheet:1';
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
function input(path,more=[]){
  const s=blank();
  try{
    s.apply({kind:'workbook.renameSheet',sheetId:first,name:'North'});
    s.apply({kind:'sheet.setRange',sheet:first,startCell:'A1',values:Array.from({length:93},(_,i)=>[i+1,i+2])});
    s.apply({kind:'sheet.setRangeStyle',sheetId:first,range:'B2',style:{numberFormat:'0.0000'}});
    s.apply({kind:'sheet.setCell',sheet:first,cell:'C15',value:null,formula:{kind:'normal',text:'SUM(B2:B5)'}});
    s.apply({kind:'sheet.setCell',sheet:first,cell:'C93',value:null,formula:{kind:'normal',text:"'North'!B93+1"}});
    s.apply({kind:'sheet.addShape',sheetId:first,name:'Last section',text:'End',geometry:'rect',
      anchor:{kind:'oneCell',from:{row:72,column:3},width:110,height:42}});
    for(const command of more)s.apply(command);
    const bytes=s.serialize();
    writeFileSync(path,bytes);
    return bytes;
  }finally{s.close()}
}

async function session(t){
  const tmp=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx-output-')));
  const project=join(tmp,'Project'),out=join(project,'Output');
  mkdirSync(out,{recursive:true});
  const previous=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(tmp,'Home');
  const runtime=new RunningTree(join(tmp,'runtime'));
  t.after(async()=>{
    await runtime.close();
    if(previous===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(tmp,{recursive:true,force:true,maxRetries:4});
  });
  const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'Whole worksheets'});
  const api=(action,args)=>runtime.dispatch(action,{workspace,...args});
  const tool=async(name,input)=>{
    let result=await api('tool.invoke',{name,input});
    if(result.detailResource)result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
    if(!result.ok)throw new Error(result.text);
    return name==='document_create'?result.text:JSON.parse(result.text);
  };
  const read=async(id,xlsx={scope:'overview'})=>{
    const view=await tool('document_read',{id,xlsx});
    assert.equal(view.content.kind,'xlsx.ast-selection');
    return {revision:view.document.revision,ast:view.content.xlsx};
  };
  const edit=async(id,command)=>tool('document_edit',{id,command,revision:(await read(id)).revision});
  const saveCopy=(id,revision,sheets,path)=>api('document.save',{copy:'xlsx-worksheets',id,revision,sheets,path});
  return {project,out,api,tool,read,edit,saveCopy};
}
const descriptor=(sourceId,sourceRevision,name='North')=>({sourceId,sourceRevision,sheetId:first,name});

test('V099 Agent copy and UI whole-sheet output use the pending source AST and reopen with the same formulas',async t=>{
  const {project,out,api,tool,read,edit,saveCopy}=await session(t);
  const path=join(project,'Source.xlsx'),source=input(path);
  const {id}=await api('document.open',{path});
  const original=await read(id);
  await edit(id,{kind:'sheet.setCell',sheet:first,cell:'B2',value:90});
  const {revision}=await read(id),sheets=[descriptor(id,revision)];
  assert.equal((await read(id,{scope:'cell',sheetId:first,cell:'C15'})).ast.cell.value,105);
  const file=join(out,'North.xlsx');
  await assert.rejects(saveCopy(id,original.revision,sheets,file),/已更改/u);
  await assert.rejects(saveCopy(id,revision,[descriptor(id,original.revision)],file),/已更改/u);
  const preview=await api('document.preview',{id,revision,sheets,view:'worksheet-output'});
  assert.deepEqual(preview.content.sheets,['North']);
  assert.deepEqual(Object.keys(preview.content).sort(),['sheets','size']);
  assert.deepEqual(readdirSync(out),[]);
  await saveCopy(id,revision,sheets,file);
  const saved=readFileSync(file);
  await assert.rejects(saveCopy(id,revision,sheets,file));
  assert.deepEqual(readFileSync(file),saved);
  const agentPath=join(out,'Agent.xlsx');
  await tool('document_create',{path:agentPath});
  const {id:agent}=await api('document.open',{path:agentPath});
  await edit(agent,{kind:'document.batch',commands:[
    {kind:'workbook.copyWorksheetFrom',...sheets[0],position:1,state:'visible'},
    {kind:'workbook.deleteSheet',sheetId:first},
  ]});
  await tool('document_save',{id:agent,revision:(await read(agent)).revision});
  await api('document.discard',{id:agent});
  for(const path of [file,agentPath]){
    const {id}=await api('document.open',{path});
    const {items}= (await read(id)).ast;
    assert.deepEqual(items.map(tab=>tab.name),['North']);
    const sheetId=items[0].id;
    const cell=async cell=>(await read(id,{scope:'cell',sheetId,cell})).ast.cell;
    assert.equal((await cell('C15')).formula.text,'SUM(B2:B5)');
    assert.equal((await cell('C15')).value,105);
    assert.equal((await cell('C93')).formula.text,"'North'!B93+1");
    assert.equal((await cell('C93')).value,95);
    assert.equal((await cell('B2')).formattedValue,'90.0000');
    const objects=(await read(id,{scope:'objects',sheetId})).ast.items;
    assert.ok(objects.some(obj=>obj.name==='Last section'));
  }
  assert.deepEqual(readFileSync(path),source);
  assert.equal((await read(id)).revision,revision);
});

test('V099 unsupported cell resources and missing dependencies leave the destination empty',async t=>{
  const {project,out,api,read,saveCopy}=await session(t);
  const cases=[
    ['Control',[{kind:'sheet.setCellCheckbox',sheetId:first,cell:'E1',checked:true}],/单元格复选框/u],
    ['External',[{kind:'sheet.insertCellImage',storage:'displayImage',sheetId:first,cell:'E1',mimeType:'image/png',dataBase64:png,alt:'Marker'}],/单元格图片/u],
    ['Rich',[{kind:'sheet.insertCellImage',storage:'richValue',sheetId:first,cell:'E1',mimeType:'image/png',dataBase64:png,alt:'Marker'}],/单元格元数据/u],
    ['Peer',[{kind:'workbook.addSheet',name:'Totals'},
      {kind:'sheet.setCell',sheet:first,cell:'E1',value:null,formula:{kind:'normal',text:'Totals!A1'}}],/跨表依赖/u],
    ['Locked',[{kind:'workbook.setSecurity',lockStructure:true}],/结构受保护/u],
  ];
  for(const [name,commands,reason] of cases){
    const path=join(project,name+'.xlsx'),bytes=input(path,commands);
    const {id}=await api('document.open',{path});
    const {revision}=await read(id),sheets=[descriptor(id,revision)];
    await assert.rejects(api('document.preview',{id,revision,sheets,view:'worksheet-output'}),reason);
    await assert.rejects(saveCopy(id,revision,sheets,join(out,'Rejected.xlsx')),reason);
    assert.deepEqual(readdirSync(out),[]);
    assert.deepEqual(readFileSync(path),bytes);
    assert.equal((await read(id)).revision,revision);
  }
});

test('V099 preserve Strict OOXML, reject duplicate sheets and block cross-workspace sources',async t=>{
  const {project,out,api,read,saveCopy}=await session(t);
  const path=join(project,'Strict.xlsx'),bytes=input(path,[{kind:'document.setConformance',conformance:'strict'}]);
  const {id}=await api('document.open',{path});
  const {revision}=await read(id),sheets=[descriptor(id,revision)];
  const file=join(out,'Strict output.xlsx');
  await assert.rejects(saveCopy(id,revision,sheets.concat(sheets),file),/重复/u);
  const other=join(project,'Other');mkdirSync(other);
  const otherFile=join(other,'Other.xlsx');input(otherFile);
  const {id:workspace}=await api('workspace.add',{name:'Other',path:other});
  const outside=await api('document.open',{workspace,path:otherFile});
  await assert.rejects(saveCopy(id,revision,[descriptor(outside.id,outside.revision)],file),/当前会话/u);
  assert.deepEqual(readdirSync(out),[]);
  await saveCopy(id,revision,sheets,file);
  const parts=unzipSync(readFileSync(file));
  assert.match(strFromU8(parts['xl/workbook.xml']),/purl\.oclc\.org\/ooxml\/spreadsheetml\/main/u);
  assert.deepEqual(readFileSync(path),bytes);
});
