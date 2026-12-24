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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {owner,tool,stage,page} from './check-pdf-core-metrics-desktop.mjs';

export const graphicsSamples=['arch07-input-62a98455f55e.pdf','arch07-stack-9582002af542.pdf'];
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function checkGraphics(ctx){
  const {until,ui,evaluate,openOffice,host,project,savedChecklistSamples,tree,activeDocument,resize,shot,toggleMax,call}=ctx;
  const report={build:sha(readFileSync(join(tree,'tree-lock.json'))),runs:[]};
  await resize(1520,970);
  await owner(ctx);
  for(const [i,name] of graphicsSamples.entries()){
    const digest=()=>sha(readFileSync(join(project,name)));
    const original=digest();
    await openOffice(name,page(1));
    const id=await activeDocument(),native=host.runtime.tree.startById('mokrew.document.pdf').get(id).native;
    const ast=native.ast();
    const query=async scope=>(await tool(ctx,'document_read',{id,pdf:{scope,page:1,lastPage:1}})).content.items;
    const state=async()=>{
      const {revision,cursor,cleanCursor,historyNode,dirty}=await host.runtime.dispatch('document.status',{id});
      const annotations=await query('annotations');
      const text=i?[]:await query('text');
      assert.equal(native.ast(),ast);
      assert.equal(digest(),original);
      assert.equal(dirty,false);
      return {revision,cursor,cleanCursor,historyNode,dirty,ast:ast.revision,annotations,
        streams:ast.pages.map(p=>p.contents.map(c=>sha(c.data))),text:text.map(item=>item.text)};
    };
    const before=await state(),pages=[];
    const inspect=async(number,points)=>{
      await until(()=>evaluate(ui(page(number))+'?.width>1'),'page canvas '+number);
      const view=await evaluate('(()=>{const c='+ui(page(number))+',ctx=c.getContext("2d"),w='+(i?140:600)+',h='+(i?80:720)+';'+
        'const rgba='+JSON.stringify(points)+'.map(([x,y])=>[...ctx.getImageData(Math.floor(x*c.width/w),c.height-1-Math.floor(y*c.height/h),1,1).data]);'+
        'return {width:c.width,height:c.height,rgba}})()');
      console.log('page',number,JSON.stringify(view));pages.push(view);return view;
    };
    if(i===0){
      const data=await inspect(1,[[115,533],[275,533],[70,533],[310,533]]);
      assert.deepEqual(data.rgba[1],data.rgba[2]);
      assert.deepEqual(data.rgba[1],data.rgba[3]);
      assert.notDeepEqual(data.rgba[0],data.rgba[1]);
      const expected=before.text.find(t=>t.includes('A417'));
      assert.ok(expected?.includes('PAGE 0001'));
      const layer=stage(1)+' .pdf-text span';
      const pos=await until(()=>evaluate('(()=>{const s=[...document.querySelectorAll('+JSON.stringify(layer)+')].find(n=>n.textContent.includes("A417"));'+
        'if(!s)return;const range=document.createRange();range.selectNodeContents(s);const r=range.getBoundingClientRect();'+
        'return {x:r.left+1,y:r.top+r.height/2,end:r.right-1,text:s.textContent}})()'),'text layer title');
      await shot('pdf-before-selection');
      const mouse=(type,x,buttons)=>call('Input.dispatchMouseEvent',{type,x,y:pos.y,button:'left',buttons,clickCount:1});
      await mouse('mousePressed',pos.x,1);
      for(let n=1;n<=10;n++)await mouse('mouseMoved',pos.x+(pos.end-pos.x)*n/10,1);
      await mouse('mouseReleased',pos.end,0);
      const selected=await evaluate('getSelection().toString()');
      console.log('selection',JSON.stringify({pos,selected,expected}));
      assert.equal(selected,pos.text);
      assert.equal(selected.replace(/\s+/gu,' '),expected.replace(/\s+/gu,' '));
      await shot('pdf-selected-title');
      const during=await state();assert.deepEqual(during,before);
      await mouse('mousePressed',pos.x,1);await mouse('mouseReleased',pos.x,0);
      await until(()=>evaluate('!getSelection().toString()'),'cancel the text selection');
      await shot('pdf-cleared-title');
      report.selection={during,selected,pos};
    }else{
      const points=[[10,10],[40,10],[120,10],[50,25],[30,40],[10,60],[124,60]];
      for(const n of [1,2]){
        const view=await inspect(n,points);
        assert.notDeepEqual(view.rgba[0],view.rgba[1]);
        assert.deepEqual(view.rgba[0],view.rgba[5]);
        assert.deepEqual(view.rgba[0],view.rgba[6]);
        assert.deepEqual(view.rgba[1],view.rgba[4]);
        assert.notDeepEqual(view.rgba[2],view.rgba[3]);
      }
      assert.deepEqual(pages[0],pages[1]);
      await shot('pdf-content-order');
    }
    const after=await state();assert.deepEqual(after,before);
    report.runs.push({name,original,pages,before,after});
    writeFileSync(join(savedChecklistSamples,'graphics.json'),JSON.stringify(report,null,2));
    await toggleMax(false);
  }
}
