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
import {strFromU8,unzipSync} from 'fflate';
import {sha,sheet} from './xlsx-function-roundtrip.mjs';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';

const file='tdf104310.xlsx';
const hash='7de82e63fcca72b43e976b58fb92281d35808875a3d94c1e3a43260f4cf1aba1';
export const quotedFixtures=[{name:file,create(path){
  const source=join(process.env.MOKREW_XLSX_VALIDATION_ORIGINALS,file);
  assert.equal(sha(readFileSync(source)),hash);
  // Keep the public original read-only. Only this new project copy is editable.
  writeFileSync(path,readFileSync(source),{flag:'wx',mode:0o600});
}}];

export async function checkQuotedValidation(ctx){
  try{await verify(ctx)}
  catch(error){
    await ctx.shot('quoted-validation-failed').catch(()=>{});
    throw error;
  }
}
async function verify(ctx){
  const t=await homeTools(ctx,'quoted-validation',file);
  const options=async()=>JSON.stringify((await t.preview('validationOptions',{sheet,cell:'C3',includeBlanks:true})).options);
  const initial=await options();
  const changed=['North, East','South "Bay"'];
  const dialog='.sheet-validation-dialog',entries=dialog+' .sheet-quick-option';
  const add=async value=>{
    await t.click(dialog+' [aria-label="添加候选项"]');
    await t.wait(entries+' input');await t.type(value);await t.enter();
    await t.gone(entries+' input');
  };
  await t.select('C1:C5');
  await t.click('.document-ribbon [data-office-tab=data]');
  await t.click(t.tool('下拉列表'));await t.wait(dialog);
  await t.shot('quoted-validation-source');
  await t.click(dialog+' [aria-label="手动添加下拉选项"]');
  for(const option of changed)await add(option);
  await t.shot('quoted-validation-manual');
  await t.click(dialog+' button[type=submit]');await t.gone(dialog);
  await t.roundtrip(initial,JSON.stringify(changed),options);
  await t.select('C3');
  await t.click(t.grid+' .sheet-validation-picker');
  const labels=await t.evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(b=>b.getClientRects().length).map(b=>b.ariaLabel)');
  assert.deepEqual(labels,changed);
  await t.shot('quoted-validation-options');await t.esc();
  await t.prove('S-G066',{initial:JSON.parse(initial),labels,selection:'C1:C5'});
  await t.finish(async native=>{
    const [rule]=native.dataValidations;
    assert.equal(native.dataValidations.length,1);
    assert.equal(rule.source,'base');assert.deepEqual(rule.ranges,['C1:C5']);
    assert.equal(await options(),JSON.stringify(changed));
    const xml=strFromU8(unzipSync(readFileSync(join(ctx.project,file)))['xl/worksheets/sheet1.xml']);
    assert.match(xml,/AlternateContent/u);assert.match(xml,/Fallback/u);
    assert.doesNotMatch(xml,/<x14:dataValidation\b/u);
    return {source:rule.source,ranges:rule.ranges,listText:rule.listText,options:JSON.parse(await options())};
  });
}
