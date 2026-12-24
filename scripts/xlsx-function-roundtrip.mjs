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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from './xlsx-session.mjs';
import {strFromU8,unzipSync} from 'fflate';

export { blank, open };
export const sheet='workbook:sheet:1';
export const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
export const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
export const range=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
export const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
export const read=(s,cell,sheetId=sheet)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
export const recalc=s=>s.apply({kind:'workbook.recalculate'});
export const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

function verify(s,cases){
  return cases.map(([cell,expr,expected,sheetId])=>{
    const c=read(s,cell,sheetId);
    const label=cell+' '+expr;
    assert.equal(c.formula?.text,expr,label);
    const type=expected===null?'blank':typeof expected==='string'?expected.startsWith('#')?'error':'formulaString':typeof expected;
    assert.equal(c.valueKind,type,label+' kind ('+JSON.stringify(c.value)+')');
    if(type==='number'){
      assert.ok(Number.isFinite(c.value)&&Math.abs(c.value-expected)<=1e-10*Math.max(1,Math.abs(expected)),
        label+' expected '+expected+' got '+c.value);
    }else assert.equal(c.value,expected,label);
    return c.value;
  });
}

// Inspect the actual serialized formula before opening the package for a
// second time, so the AST parser cannot mask a changed spelling or prefix.
function checkParts(bytes,cases){
  const parts=unzipSync(bytes);
  const xml=new Map();
  for(const [ref,expr,,sheetId=sheet] of cases){
    if(!xml.has(sheetId))xml.set(sheetId,strFromU8(parts['xl/worksheets/sheet'+sheetId.split(':').at(-1)+'.xml']));
    const re=new RegExp('<(?:\\w+:)?c\\b[^>]*\\br="'+ref+'"[^>]*>\\s*<(?:\\w+:)?f(?: [^>]*)?>([^<]*)<');
    const encoded=expr.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
    const stored=xml.get(sheetId).match(re)?.[1]?.replaceAll('&quot;','"').replaceAll('&apos;',"'");
    assert.equal(stored,encoded,ref+' serialized formula');
  }
}
export function round(s,file,options,cases,extra=()=>{}){
  recalc(s);
  const values=verify(s,cases);
  extra(s);
  const outputs=[];
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    checkParts(bytes,cases);
    const t=open(file,bytes,options);
    try{
      const cached=verify(t,cases);
      extra(t);
      recalc(t);
      const calculated=verify(t,cases);
      extra(t);
      assert.deepEqual(cached,calculated);
      outputs.push({mode,sha256:sha(bytes),cached,calculated});
    }finally{t.close()}
  }
  return {cases,values,outputs};
}

// Compare each output slot before and after both compilers and explicit recalculation.
export function roundMatrices(s,file,options,cases,matrices={},extra=()=>{}){
  const verify=t=>{
    for(const [anchor,values] of Object.entries(matrices)){
      const row=Number(anchor.slice(1)), start=anchor.charCodeAt(0);
      for(const [i,line] of values.entries())for(const [j,value] of line.entries()){
        const cell=String.fromCharCode(start+j)+(row+i);
        const item=read(t,cell);
        assert.equal(item.value,value,cell+' of '+anchor);
        if(typeof value==='string'&&value.startsWith('#'))assert.equal(item.valueKind,'error',cell);
      }
    }
    extra(t);
  };
  return {matrices,...round(s,file,options,cases,verify)};
}
