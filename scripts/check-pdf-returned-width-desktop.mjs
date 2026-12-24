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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {editReady,tool,action,doubleClick,page,stage} from './check-pdf-core-metrics-desktop.mjs';

const sample='pdf-returned-narrow-cell-20261217-b914.pdf';
export const pdfReturnedWidthFixtures=[sample];

export async function checkPdfReturnedWidthDesktop(ctx) {
  const {hit,evaluate,until,call,ui,activeDocument,project,savedChecklistSamples,host,shot,saveDocument,reopenSavedOffice}=ctx;
  const path=join(project,sample),original=readFileSync(path);
  const id=await editReady(ctx,sample,1);
  const status=()=>host.runtime.dispatch('document.status',{id});
  const read=async(pdf)=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{page:1,...pdf}})).content;
  const lines=async()=>(await read({scope:'text',order:'drawing'})).items.map(r=>[r.text,...[r.x,r.y,r.width,r.height].map(v=>+v.toFixed(3))]);
  const pathOps=new Set(['m','l','c','v','y','h','re','S','s','f','f*','B','B*','b','b*','W','W*']);
  async function grid(){
    const result=[];
    for(const {objectNumber,generationNumber} of (await read({scope:'page'})).streams) {
      let cursor;
      do {
        const row=await read({scope:'content-stream',objectNumber,generationNumber,limit:100,...(cursor?{cursor}:{})});
        result.push(...row.nodes.filter(n=>pathOps.has(n.operator)).map(n=>[n.operator,n.operands]));
        cursor=row.nextCursor;
      }while(cursor);
    }
    return result;
  }
  const rows=await lines(),geometry=await grid(),before=await status();
  const index=rows.findIndex(r=>r[0]==='D');
  assert.ok(index>=0 && geometry.length>0);
  const field=stage(1)+' .pdf-inline-text-input';
  const targets=stage(1)+' [data-pdf-inline-text-target]';
  const point=await until(()=>evaluate('(()=>{const n=Array.from(document.querySelectorAll('+JSON.stringify(targets)+')).find(el=>el.textContent==="D");if(!n)return;const r=n.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2}})()'),'locate D in its narrow cell');
  await doubleClick(ctx,point);
  const initial=await until(()=>evaluate(ui(field)+'?.value'),'focus the original native operand');
  console.log('Narrow cell draft',initial,point);
  assert.equal(initial.split('D').length,2);
  const offset=initial.indexOf('D');
  const flow='select[aria-label="文字排法"]';
  assert.equal(await evaluate(ui(flow)+'?.value'),'preserve-position');
  assert.ok(await evaluate(ui(flow)+'?.offsetWidth>0'));
  const replace=async text=>{
    await evaluate('(()=>{const el='+ui(field)+';el.focus();el.setSelectionRange('+offset+','+(offset+1)+')})()');
    await call('Input.insertText',{text});
  };
  await replace('M');
  const error=stage(1)+' .pdf-inline-text-error:not([hidden])';
  const rejection=await until(()=>evaluate(ui(error)+'?.textContent'),'reject a wider glyph before commit');
  console.log('Narrow cell rejection',rejection);
  assert.match(rejection,/第 1 页.*字符位置 0.*8\.33 pt.*7\.22 pt.*1\.11 pt/u);
  assert.deepEqual(await status(),before);
  assert.deepEqual(await lines(),rows);
  assert.deepEqual(await grid(),geometry);
  assert.deepEqual(readFileSync(path),original);
  await shot('pdf-k00-012-blocked');
  await replace('I');
  await until(()=>evaluate('!'+ui(error)),'clear overflow after the narrower replacement');
  await hit('commit I inside the original advance',action('应用改字')+':enabled');
  await until(async()=> (await status()).cursor===1,'commit the one legal edit');
  const expected=structuredClone(rows);
  expected[index][0]='I';expected[index][3]=2.78;
  assert.deepEqual(await lines(),expected);
  assert.deepEqual(await grid(),geometry);
  const history=async(label,cursor)=>{
    await hit(label,'.office-quick-actions '+action(label)+':enabled');
    await until(async()=> (await status()).cursor===cursor,'history cursor '+cursor);
  };
  await history('撤销',0);assert.deepEqual(await lines(),rows);
  await history('重做',1);assert.deepEqual(await lines(),expected);
  await saveDocument();
  const saved=readFileSync(path);
  assert.notDeepEqual(saved,original);
  await reopenSavedOffice(sample,page(1));
  assert.deepEqual(await lines(),expected);
  assert.deepEqual(await grid(),geometry);
  await shot('pdf-k00-012-reopened');
  writeFileSync(join(savedChecklistSamples??project,'narrow-reopened.pdf'),saved);
  writeFileSync(join(savedChecklistSamples??project,'narrow-reopened.json'),JSON.stringify({
    sample,index,initial,point,rejection,rows,expected,geometry
  },null,2));
}
