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
import { installed, treeLock } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';
const { create } = await installed('growth.document.xlsx/dist/format.js');

const id='names',sheet='workbook:sheet:1',out=resolve(process.argv[2]);
const name='arch07-X417-73b932fb.xlsx',src=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx',name);
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const build=hash(readFileSync(treeLock)),original=hash(readFileSync(src));
mkdirSync(out,{recursive:true});
const f=create();
const open=async (file,path)=>{
  await f.open({id,path:join(out,file),name:file,bytes:readFileSync(path),history:[],cleanCursor:0,cursor:0,isolatedRead:false});
  return f.get(id).native;
};
const read=(s,scope)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell:'D1'}}).xlsx;
const define=(col,local=true)=>({kind:col?'workbook.upsertDefinedName':'workbook.deleteDefinedName',name:'ScopeRate',
  ...local&&{scopeSheetId:sheet},...col&&{formula:"'Data'!$"+col+"$1"}});
const formula={kind:'sheet.setCell',sheet,cell:'D1',value:null,formula:{kind:'normal',text:'ScopeRate+1'}};
const check=(s,col)=>{
  const value=read(s,'cell').cell;
  assert.equal(value.formula.text,formula.formula.text);
  assert.equal(value.value,[418,419,837][col-1]);
  const incoming=read(s,'precedents');
  assert.deepEqual(incoming.items,[{sheetId:sheet,left:col,right:col,top:1,bottom:1}]);
  const row=s.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:1,columnStart:4,columnCount:1});
  assert.equal(row.rows[0].cells[0].value,String(value.value));
  return {value:value.value,formula:value.formula.text,binding:incoming.items[0],generation:s.state().generation};
};
const steps=[];
let session=await open('scope.xlsx',src);
for(const [label,command,col,previous] of [
  ['local',{kind:'document.batch',commands:[define('A',false),define('B'),formula]},2,null],
  ['modify',define('C'),3,2],['delete',define(null),1,3]]){
  const before=previous&&check(session,previous);
  assert.ok(session.apply(command).changed);
  const after=check(session,col);
  assert.ok(session.undo());
  let undo=null;
  if(previous)undo=check(session,previous);
  else assert.equal(read(session,'cell').cell.value,null);
  assert.ok(session.redo());
  const redo=check(session,col);
  const bytes=await f.serialize(id,false,{saveId:label});
  const file=label+'.xlsx',path=join(out,file);
  writeFileSync(path,bytes);
  const data=readFileSync(path);
  f.saved(id,Uint8Array.from(data),label);
  const xml=strFromU8(unzipSync(data)['xl/workbook.xml']);
  assert.equal(xml.split('name="ScopeRate"').length-1,col===1?1:2);
  f.close(id);
  session=await open(file,path);
  const cold=check(session,col);
  steps.push({label,before,after,undo,redo,file,cold,output:hash(data)});
}
assert.ok(session.apply(define('B')).changed);
check(session,2);assert.ok(session.undo());check(session,1);
f.close(id);
assert.equal(hash(readFileSync(src)),original);
writeFileSync(join(out,'bindings.json'),JSON.stringify({name,build,original,steps},null,2)+'\n');
console.log(steps.map(v=>v.cold.value));
