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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';

export {homeFixtures};
export async function checkCountArguments(ctx){
  const t=await homeTools(ctx,'count-arguments');
  const many=count=>'COUNTA('+Array(count).fill('1').join(',')+')';
  const cases=[['H4','COUNTA()','#VALUE!'],['H5',many(255),'255'],['H6',many(256),'#VALUE!'],
    ['H7','COUNTA("",1/0,FALSE,L7)','3'],['H8','COUNTA(A4:A303)','18'],['H9','COUNTA({1,2,3,4,5})','5'],
    ['J4','INDIRECT(#NAME?)','#NAME?'],['J5','INDIRECT("A1",#NAME?)','#NAME?'],
    ['J6','ERROR.TYPE(INDIRECT(#NAME?))','5'],['J7','ROW(INDIRECT(#NAME?))','#NAME?'],
    ['J8','IFERROR(INDIRECT(#NAME?),17)','17'],['J9','OFFSET(A1,#NAME?,0)','#NAME?'],
    ['J10','INDIRECT(J4)','#NAME?'],['K4','RAND(1/0)','#VALUE!'],
    ['K5','RANDBETWEEN(#NAME?,1)','#NAME?']];
  try{
    const observed=async()=>{
      const cells=await t.read();
      return cases.map(([ref])=>[ref,cells[ref]?.formula,String(cells[ref]?.value)]);
    };
    for(const [ref,expr,expected] of cases){
      await t.select(ref);await ctx.pressEnter(t.bar,'='+expr);
      await t.roundtrip('',expr,async()=>(await t.read())[ref]?.formula??'');
      const cell=(await t.read())[ref];
      assert.equal(String(cell.value),expected,ref);
      await t.select(ref);
      assert.equal(await t.value(t.bar),'='+expr);
    }
    const initial=await observed();
    assert.deepEqual(initial,cases);
    await t.prove('S-00',{cases:initial});
    await t.shot('count-arguments-values');
    await t.finish(async()=>{
      const reopened=await observed();
      assert.deepEqual(reopened,cases);
      await t.shot('count-arguments-reopened');
      return {cases:reopened};
    });
  }catch(error){
    await t.shot('count-arguments-failed').catch(()=>{});
    throw error;
  }
}
