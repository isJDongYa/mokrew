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
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {sha,sheet} from './xlsx-function-roundtrip.mjs';

const name='visual-formulas.xlsx';
export const visualFormulaFixtures=[{name,create(path){
  const bytes=readFileSync(process.env.MOKREW_XLSX_VISUAL_ORIGINAL);
  assert.equal(sha(bytes),'cee369f42a1821b53b2ad3ad2fffa61ca17ca7739f48c5f5c9da68363b82ad30');
  writeFileSync(path,bytes,{flag:'wx',mode:0o600});
}}];

export async function checkVisualFormulas(ctx){
  const t=await homeTools(ctx,'visual-formulas',name);
  const lookup=async(scope,cell)=>(await t.preview('xlsx-agent-ast',{selector:{scope,sheetId:sheet,cell}})).xlsx;
  const marker=async()=>String((await lookup('cell','P5')).cell.value??'');
  const inspect=async stage=>{
    if(!await t.shown(t.field))await t.click('.document-mode[aria-label="编辑"]');
    await t.wait(t.field);
    await t.select('I3');
    const rules=[];
    for(const [cell,value,kind] of [['G3',42815,'colorScale'],['H3',527.51,'iconSet'],['I3',2977.81,'dataBar']]){
      assert.equal((await lookup('cell',cell)).cell.value,value);
      const matches=(await lookup('details',cell)).items.filter(r=>r.kind==='conditional');
      assert.equal(matches.length,1);
      const {formulas,activeVisual}=matches[0];
      assert.equal(activeVisual.kind,kind);
      assert.equal(formulas.length,kind==='iconSet'?0:1);
      if(formulas.length)assert.ok(formulas[0].includes('$'+cell[0]+'$1:$'+cell[0]+'$64'));
      rules.push({cell,value,kind,formulas,activeVisual});
    }
    assert.equal(rules[0].activeVisual.color,'#F97F6F');
    assert.equal(rules[1].activeVisual.iconIndex,1);
    assert.equal(rules[2].activeVisual.percentage,18.79);
    const bar='td[data-cell="I3"] .worksheet-conditional-bar';
    await t.wait(bar);
    assert.equal(await t.evaluate(t.ui(bar)+'.dataset.percentage'),'18.79');
    await t.shot('visual-formulas-'+stage);
    return rules;
  };
  try{
    const rules=await inspect('opened');
    assert.equal((await lookup('cell','P5')).cell.present,false);
    await t.select('P5');
    await ctx.pressEnter(t.bar,'104');
    await t.roundtrip('','104',marker);
    assert.deepEqual(await inspect('edited'),rules);
    await t.prove('S-00',{rules});
    await t.finish(async native=>{
      assert.equal(native.conditionalFormattingRules.length,12);
      const helpers=native.conditionalFormattingRules.filter(r=>r.visual&&r.formulas.length);
      assert.equal(helpers.length,6);
      assert.equal(await marker(),'104');
      const opened=await inspect('reopened');
      assert.deepEqual(opened,rules);
      return {marker:104,rules:opened,helpers:helpers.length};
    });
  }catch(error){
    await t.shot('visual-formulas-failed').catch(()=>{});
    throw error;
  }
}
