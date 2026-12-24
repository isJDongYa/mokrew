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
// The checking paths here operate only on captured outputs. Build the expected
// integer values independently of the workbook's evaluator and scheduling order.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
const { createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
import {fixture,patch,sheet,set,formula} from './xlsx-review-fixtures.mjs';
const folder=process.argv[2],targets=process.argv.slice(3);
const hash=data=>createHash('sha256').update(data).digest('hex');
function expected(a,b,root){
  const n=8192,c=(root==='B1'?b:a)+1;
  const values=new Map();
  let f=0,g=0,h=0;
  for(let i=1;i<=n;i++){
    const forward=c+i-1,back=c+n-i,p=forward*2,q=back*3;
    const items=[forward,back,p,q,p+q,b+i,b-i,2*b+i,3*b-i,7*b,14*b,a+i];
    for(const [j,col] of [...'ABCDEFGHIJKL'].entries())values.set(col+(i+2),items[j]);
    f+=p+q;g+=14*b;h+=a+i;
  }
  const top=[c,c+n-1,c+n-1,f,g,h,f+g+h];
  for(const [i,col] of [...'CDEFGHI'].entries())values.set(col+'1',top[i]);
  assert.equal(values.size,98311);
  const digest=createHash('sha256');
  for(const pair of values)digest.update(JSON.stringify(pair));
  return {values,I1:top.at(-1),fingerprint:digest.digest('hex')};
}
function checkpoint(label,raw,a,b,root,cache=false) {
  const {values,I1,fingerprint}=expected(a,b,root);
  const original=hash(raw),book=open('graph.xlsx',raw,{preview:false,calculateOnOpen:!cache});
  try{
    const ast=book.ast();
    const model=ast.worksheets.get(sheet);
    const addrs=new Set();
    for(const cell of model.cells){
      if(!cell.formula)continue;
      assert.equal(cell.content?.kind,'number',cell.reference);
      assert.equal(cell.content?.value,values.get(cell.reference),label+': '+cell.reference);
      addrs.add(cell.reference);
    }
    assert.equal(addrs.size,98311);
    let cached=0;
    if(cache){
      const part='xl/worksheets/sheet1.xml';
      const xml=strFromU8(unzipSync(raw,{filter:x=>x.name===part})[part]);
      for(const [,address,body] of xml.matchAll(/<c\b[^>]*? r="([A-Z]+[0-9]+)"[^>]*>([\s\S]*?)<\/c>/gu)){
        if(!values.has(address))continue;
        assert.match(body,/<f\b/u);
        assert.equal(Number(body.match(/<v>([^<]+)<\/v>/u)?.[1]),values.get(address),address);
        cached++;
      }
      assert.equal(cached,98311);
    }
    const entry={label,a,b,root,checked:addrs.size,cached,I1,fingerprint,original};
    console.log(JSON.stringify(entry));
    writeFileSync(join(folder,'proof-'+label+'.json'),JSON.stringify(entry));
  }finally{book.close()}
}
for(const name of targets){
  if(name==='duplicate'){
    const bytes=patch(fixture('graphV'),{'xl/calcChain.xml':x=>x.replace('</calcChain>','<c r="C1" i="1"/><c r="C1"/><c r="X999999"/></calcChain>')});
    const stale=patch(fixture('graphU'),{'xl/calcChain.xml':x=>x.replace('</calcChain>','<c r="X999999"/></calcChain>')});
    for(const [key,raw,reason] of [['duplicate',bytes,/Duplicate XLSX calculation chain cell/u],
        ['expired',stale,/does not contain a formula/u]]){
      writeFileSync(join(folder,key+'.xlsx'),raw);
      assert.throws(()=>open('graph.xlsx',raw,{preview:false,calculateOnOpen:true}),e=>{
        writeFileSync(join(folder,key+'.json'),JSON.stringify({message:e.message,digest:hash(raw)}));
        return reason.test(e.message);
      });
    }
    continue;
  }
  if(name==='stale'){
    const book=open('stale.xlsx',fixture('graphX'),{preview:false,calculateOnOpen:true});
    try{
      book.apply(set('A1',8));book.apply(set('B1',121));
      const stale=book.prepare(formula('C1','A1+999'));
      assert.equal(stale.status,'ready');
      book.apply(formula('C1','B1+1'));const saved=book.save();
      assert.ok(book.undo());assert.throws(()=>book.commit(stale.token),{code:'XLSX_STALE_PLAN'});
      assert.ok(book.redo());
      const read=()=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:'I1'}}).xlsx.cell;
      assert.equal(read().value,220250112);
      writeFileSync(join(folder,'stale.json'),JSON.stringify({before:stale.summary,after:read(),saved:hash(saved),state:book.state()}));
    }finally{book.close()}
    continue;
  }
  const key=name.endsWith('u')?'graphU':name.endsWith('v')?'graphV':'graphX';
  const report=JSON.parse(readFileSync(join(folder,name+'.json')));
  assert.equal(report.events.at(-1).step,'verified');
  assert.equal(hash(fixture(key)),report.original);
  const bytes=readFileSync(join(folder,'07-'+name+'.xlsx'));
  if(name.startsWith('XC-01')){
    checkpoint(name+'-source',fixture(key),9,71,'A1');
    checkpoint(name+'-first',readFileSync(join(folder,name+'-first.xlsx')),10,71,'A1',true);
    checkpoint(name+'-second',readFileSync(join(folder,name+'-second.xlsx')),11,71,'A1',true);
    checkpoint(name+'-last',bytes,10,71,'A1',true);
  }else checkpoint(name,bytes,name==='XC-02'?17:8,121,'B1',true);
}
