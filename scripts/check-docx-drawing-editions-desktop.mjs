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
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {diagramFixtures} from './check-docx-diagram-desktop.mjs';
import {diagramHierarchyFixtures} from './check-docx-diagram-hierarchy-desktop.mjs';

export const files=[diagramFixtures[0],diagramHierarchyFixtures[0]];

// A nearby text edit must not regenerate cached drawing markup from one edition's projection.
export async function editions(c){
  const cache='word/diagrams/drawing1.xml';
  for(const [index,name] of files.entries()){
    if(index)await c.toggleMax(false);
    const tag=index?'drawing-d140':'drawing-d088';
    const d=await setup(c,name,tag);
    const text='Verified routing '+tag+'.';
    const xml=Buffer.from(d.before[cache]).toString();
    const expected=[...xml.matchAll(/<a:t>([^<]+)<\/a:t>/gu)].map(m=>m[1]).sort();
    const attributes=xml.match(/\bspcFirstLastPara="0"/gu)?.length;
    assert.equal(attributes,index?8:3);
    assert.equal(expected.length,index?7:3);
    const check=async(stage,edited)=>{
      const word=await d.word();
      assert.equal(word.blocks.filter(b=>b.text===text).length,Number(edited));
      const labels=await c.until(()=>c.evaluate('('+function(count){
        const graphic=document.querySelector('.document-body .office-page .word-diagram');
        if(!graphic)return;
        const frame=graphic.getBoundingClientRect();
        const items=[...graphic.querySelectorAll('.word-diagram-label')];
        if(items.length!==count||frame.width<=100)return;
        return items.map(n=>{
          const r=n.getBoundingClientRect();
          return [n.textContent,r.x-frame.x,r.y-frame.y,r.width,r.height,getComputedStyle(n).color];
        });
      }+')('+expected.length+')'),tag+' diagram labels '+stage);
      assert.deepEqual(labels.map(parts=>parts[0]).sort(),expected);
      assert.ok(labels.every(p=>p[3]>0&&p[4]>0));
      await d.step(stage,{cache,attributes,labels});
      return labels;
    };
    const original=await check('opened',false);
    await c.shot(tag+'-original');
    await c.mouseClick('[role=tab][aria-label="插入"]');
    await d.command('插入段落');
    await d.observe('.form-popover textarea');
    await c.valueOf('.form-popover textarea',text);
    await c.mouseClick('.form-popover button[type=submit]');
    await d.count(1);
    assert.deepEqual(await check('added',true),original);
    await d.back('撤销',0);
    assert.deepEqual(await check('undo',false),original);
    await d.back('重做',1);
    assert.deepEqual(await check('redo',true),original);
    const saved=await d.save(/^word\/document\.xml$/u);
    assert.deepEqual(saved[cache],d.before[cache]);
    assert.deepEqual(await check('cold',true),original);
  }
  c.passed('IS-04');
}
