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
// Direct call evidence comes from the evaluator, never from formula spelling or cached values.
import assert from 'node:assert/strict';
import {observeXlsxCalls} from './xlsx-evaluation-observer.mjs';
import {readFileSync,writeFileSync,mkdirSync,existsSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {localFunctions,expressionFor,modes,checkMatrix,sha,formulaMatrixInput} from './xlsx-regression-contract.mjs';

const out=resolve(process.argv[2]??'dist/test-results/xlsx-matrix');
const privateRun=process.argv.includes('--fixture');
mkdirSync(out,{recursive:true});
const file=name=>join(out,name);
const protectedFiles=['证据摘要.tsv','验收摘要.json','release-review.json'];
if(!privateRun)protectedFiles.push('Mokrew-Core2.xlsx');
for(const name of protectedFiles)
  assert.ok(!existsSync(file(name)),'refuse to overwrite captured evidence in '+out);
if(privateRun)for(const name of ['参数矩阵.json','函数覆盖.tsv','回归版本.json'])
  assert.ok(!existsSync(file(name)),'use a fresh evidence directory: '+name);
const calls=new Map();
observeXlsxCalls((ast,value,context)=>{
  calls.set(context.cell?.reference+'!'+ast.name,{count:ast.arguments.length,
    nodes:ast.arguments.map(a=>a.kind),type:value.kind,code:value.code});
});
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const {xlsxFunctionInventory:inventory}=await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js');
const local=localFunctions(inventory);
const sheet='workbook:sheet:1';
const options={preview:false,clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN',documentPath:'check.xlsx'}};
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
const source=privateRun?readFileSync(file('Mokrew-Core2.xlsx')):formulaMatrixInput(blank,options);
if(privateRun)assert.equal(sha(source),'a89354ec387fdccfe3c1f4e0552105b6c58b194b5c6bec4ad2c81fcff3dd30b4');
const rows=[];
for(const mode of modes){
  const s=open('check.xlsx',source,options);
  const cases=local.map((item,i)=>({name:item.name,mode,expression:expressionFor(item,mode),
    address:'P'+(i+10),minimum:item.minimumArguments??1,maximum:item.maximumArguments}));
  let reopened;
  try{
    calls.clear();
    s.apply({kind:'document.batch',commands:cases.map(({address,expression})=>({
      kind:'sheet.setCell',sheet,cell:address,value:null,formula:{kind:'normal',text:expression}}))});
    s.apply({kind:'workbook.recalculate'});
    const observed=new Map(calls);
    reopened=open('check.xlsx',s.serialize(),options);
    for(const row of cases){
      const a=read(s,row.address),b=read(reopened,row.address);
      rows.push({...row,evaluation:observed.get(row.address+'!'+row.name),value:a.value,
        source:a.resultSource??a.calculationIssue?.code,canonical:a.formula?.text,
        saved:b.formula?.text,reopened:b.value,same:a.formula?.text===b.formula?.text&&a.value===b.value});
    }
    console.log(mode,cases.length,'direct hits',cases.filter(c=>observed.has(c.address+'!'+c.name)).length);
  }finally{reopened?.close();s.close();}
}
checkMatrix(rows,local);
const matrix=JSON.stringify(rows,null,2)+'\n';
const index=[['函数','最少','最多','调用命中','结果及公式重开一致',...modes]];
for(const item of local){
  const group=rows.filter(r=>r.name===item.name);
  index.push([item.name,item.minimumArguments,item.maximumArguments,group.length,true,...group.map(r=>r.evaluation.code??r.evaluation.type)]);
}
writeFileSync(file('参数矩阵.json'),matrix);
writeFileSync(file('函数覆盖.tsv'),index.map(r=>r.join('\t')).join('\n')+'\n');
writeFileSync(file('回归版本.json'),JSON.stringify({version:3,fixture:privateRun,input:sha(source),matrix:sha(matrix),
  catalog:sha(JSON.stringify(inventory)),local:local.length,modes,rows:rows.length},null,2)+'\n');
console.log('matrix verified',local.length,rows.length);
