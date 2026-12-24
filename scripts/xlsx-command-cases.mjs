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
// Compare argument shapes without recording user strings, formula text or IDs.
// Exercise the actual protocol guard on a malformed copy of each successful
// shape. This is test instrumentation, never an extra edit of the workbook.
import assert from 'node:assert/strict';

const enumFields=new Set(['mode','operation','paste','pasteMode','direction','type','order','action','chartType','state']);
function shape(value,key) {
  if(value===null)return 'null';
  if(Array.isArray(value))return 'array'+(value.length===0?'0':value.length===1?'1':'N');
  if(typeof value==='boolean')return String(value);
  if(typeof value==='number'){
    if(!Number.isFinite(value))return 'invalid';
    if(key==='count')return value===1?'one':'many';
  }
  if(typeof value==='string'&&key==='dateSystem')return ['1900','1904'].includes(value)?value:'invalid';
  if(typeof value==='string'&&enumFields.has(key)&&/^[a-zA-Z-]{1,30}$/u.test(value))return value;
  if(typeof value==='string'&&['range','reference'].includes(key))return value.includes(':')?'area':'cell';
  if(typeof value==='object'&&value&&typeof value.kind==='string'&&/^[a-zA-Z-]{1,32}$/u.test(value.kind))return value.kind;
  return typeof value;
}
function invalid(c){
  switch(c.kind){
    case 'document.batch':return {commands:[]};
    case 'sheet.setCell':return c.formula?{formula:[]}: {value:Infinity};
    case 'sheet.setTypedCell':return {content:null};
    case 'sheet.setRange':return {values:[[1],[2,3]]};
    case 'sheet.copyCell':case 'sheet.moveCell':return {sourceCell:''};
    case 'sheet.copyRange':case 'sheet.moveRange':return {destinationCell:''};
    case 'sheet.sortRange':return {keys:[{column:1,order:'wrong'}]};
    case 'sheet.setRangeStyle':return {style:[]};
    case 'sheet.setComment':return {text:null};
    case 'workbook.upsertDefinedName':case 'workbook.addSheet':case 'workbook.renameSheet':return {name:''};
    case 'sheet.insertRows':case 'sheet.insertColumns':case 'sheet.deleteRows':case 'sheet.deleteColumns':return {count:0};
    default:{
      for(const id of ['sheetId','sheet','cell','sourceSheetId','destinationSheetId','startCell','destinationCell','sourceCell'])
        if(Object.hasOwn(c,id))return {[id]:null};
      return {preconditions:[null]};
    }
  }
}
const verified=new Map();
export function assertCommandBoundary(command,check) {
  const keys=Object.keys(command).filter(k=>k!=='kind'&&/^[a-zA-Z][a-zA-Z0-9]*$/u.test(k)).sort();
  const signature=keys.map(k=>k+'='+shape(command[k],k)).join(',')||'default';
  const key=command.kind+'~'+signature;
  if(verified.has(key))return verified.get(key);
  const bad=invalid(command);
  const profile=keys.filter(k=>!['requires','preconditions','commandVersion','revisionIdentity','argumentProfile'].includes(k))
    .map(k=>k+'='+shape(command[k],k)).join(',')||'default';
  const strict={...command,argumentProfile:profile,commandVersion:1};
  check(strict);
  const first=profile.split('=')[0];
  const missing={...strict};
  delete missing[profile==='default'?'kind':first];
  assert.throws(()=>check(missing));
  assert.throws(()=>check({...strict,unrecognizedField:1}),{code:'XLSX_INVALID_ARGUMENT'});
  assert.throws(()=>check({...strict,argumentProfile:'?' }),{code:'XLSX_INVALID_ARGUMENT'});
  assert.throws(()=>check({...strict,commandVersion:2}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  for(const field of keys.filter(k=>enumFields.has(k)))
    assert.throws(()=>check({...strict,[field]:'WrongEnum'}),{code:'XLSX_INVALID_ARGUMENT'});
  assert.throws(()=>check({...command,...bad,commandVersion:1}),{code:'XLSX_INVALID_ARGUMENT'});
  assert.throws(()=>check({...strict,sourceEntries:[]}),{code:'XLSX_INVALID_ARGUMENT'});
  const {argumentProfile,requires,...local}=command;
  assert.throws(()=>check({...local,sourceEntries:[]}),{code:'XLSX_OWNERSHIP_CONFLICT',fields:['sourceEntries']});
  assert.throws(()=>check({...command,requires:['missing-feature']}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  const result=signature+'~'+Object.keys(bad)[0];
  verified.set(key,result);
  return result;
}
