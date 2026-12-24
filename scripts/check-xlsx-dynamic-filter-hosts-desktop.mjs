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
import {unzipSync} from 'fflate';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {sha} from './xlsx-function-roundtrip.mjs';

// The import set pairs real worksheet thresholds with an ISO-date control.
const imported=[
  {id:'autofilter2',types:['M4'],part:'xl/worksheets/sheet3.xml'},
  {id:'DynamicAutoFilter',types:['aboveAverage','belowAverage'],part:'xl/worksheets/sheet1.xml'},
  {id:'filter-type-iso-dates',types:['M6'],part:'xl/pivotTables/pivotTable5.xml',strict:true},
];
// The four nested-host controls come from check-xlsx-dynamic-filter-hosts.mjs.
const names=['views-strict','views-transitional','report-strict','report-transitional'];
function sampleFiles(ids,folder){
  return ids.map(id=>({name:id+'.xlsx',create(path){
    const input=join(folder,id+'.xlsx');
    writeFileSync(path,readFileSync(input),{flag:'wx',mode:0o600});
  }}));
}
export const dynamicHostFixtures=sampleFiles(names,process.env.MOKREW_XLSX_DYNAMIC_HOSTS);
export const dynamicImportedFixtures=sampleFiles(imported.map(v=>v.id),process.env.MOKREW_XLSX_DYNAMIC_IMPORT);
const dialog='.workbook-package-dialog[open]';
const group=dialog+' .workbook-package-records [data-compatibility-lexical="dynamic-filter"] dl';
const ribbon='.document-ribbon:not([hidden])';
const button=ribbon+' button[aria-label="打印网格线"]';
async function checkHost(ctx,id,external){
  const {hit,valueOf,until,evaluate,ui,shot,project}=ctx;
  const pivot=id.startsWith('report-'),strict=external?.strict||id.endsWith('-strict');
  const part=external?.part??(pivot?'xl/pivotTables/compact-layout.xml':'xl/dialogsheets/sheet1.xml');
  const file=id+'.xlsx',path=join(project,file),record='dynamic-'+id;
  const t=await homeTools(ctx,record,file);
  const original=sha(unzipSync(readFileSync(path))[part]);
  async function inspect(step){
    if(!await t.shown(t.field))await hit('edit spreadsheet','.document-mode[aria-label="编辑"]');
    await hit('open File actions',ribbon+' .office-file-menu');
    await hit('inspect package','[role=menuitem][aria-label="检查工作簿封装"]');
    await hit('inspect lexical forms',dialog+' [data-workbook-package-section="compatibility-lexicals"]');
    await t.wait(dialog+' .workbook-package-records dl');
    await valueOf(dialog+' input[type=search]',external?'dynamic-filter':pivot?'pivotFilterId':'customView');
    await hit('search retained filters',dialog+' button[aria-label="查找"]');
    const rows=()=>evaluate('[...document.querySelectorAll('+JSON.stringify(group)+')].map(dl=>'+
      'Object.fromEntries([...dl.querySelectorAll("dt")].map(dt=>[dt.textContent,dt.nextElementSibling.textContent])))');
    await until(async()=>{
      const list=await rows();
      if(external)return list.length===external.types.length&&list.every(item=>external.types.includes(item.type));
      return list.length===2&&list.every(item=>item[pivot?'pivotFilterId':'customView']);
    },'retained filters for '+id);
    const result=await rows();
    if(external){
      assert.deepEqual(result.map(row=>row.type),external.types);
      assert.ok(Object.values(result[0]).includes(part));
      for(const row of result){
        assert.equal(row.conformance,strict?'strict':'transitional');
        assert.equal(row.warning,undefined);
        assert.equal(row.val,row.type.endsWith('Average')?'3':undefined);
        assert.equal(row.valIso,undefined);
        assert.equal(row.maxVal,undefined);
        assert.equal(row.maxValIso,undefined);
        if(strict){assert.equal(row.pivotFilterId,'3');assert.equal(row.field,'1')}
      }
    }else{
      const threshold=result.find(row=>row.type==='aboveAverage');
      assert.equal(threshold.conformance,strict?'strict':'transitional');
      assert.equal(threshold.val,pivot?'12.50':'12.5');
      if(strict)assert.match(threshold.warning,/Strict .*val and valIso/);
      else assert.equal(threshold.warning,undefined);
      const other=result.find(row=>row.type===(pivot?'today':'belowAverage'));
      assert.ok(Object.values(other).includes(part));
      assert.equal(other.valIso,'2026-12-16T00:00:00');
      assert.equal(other.val,undefined);
      if(pivot){
        assert.equal(other.pivotFilterId,'12');assert.equal(threshold.pivotFilterId,'13');
        assert.equal(other.warning,undefined);
      }else{
        assert.equal(other.customView,threshold.customView);
        assert.match(other.warning,/Preserve the source/);
      }
    }
    await shot(record+'-'+step);
    await hit('close package reports',dialog+' button[aria-label="关闭"]');
    await t.gone(dialog);
    return result;
  }
  const observed=await inspect('before');
  const layout=ribbon+' [role=tab][aria-label="页面"]';
  await hit('open page settings',layout);
  const state=async()=>{
    if(!await t.shown(button))await hit('return to page settings',layout);
    return evaluate(ui(button)+'.getAttribute("aria-pressed")');
  };
  const before=await state();
  assert.ok(['false','true'].includes(before));
  await t.click(button);
  await t.roundtrip(before,before==='false'?'true':'false',state);
  await t.prove('CT_DynamicFilter',{observed,gridLines:await state()});
  await t.finish(async()=>{
    // A worksheet may carry the page-setting edit itself. Independent
    // report parts must remain byte-for-byte untouched.
    if(!external||strict)assert.equal(sha(unzipSync(readFileSync(path))[part]),original);
    const reopened=await inspect('after');
    assert.deepEqual(reopened,observed);
    await hit('check persisted page settings',layout);
    assert.notEqual(await state(),before);
    return {observed:reopened,gridLines:await state(),part,original};
  });
}
export async function checkDynamicHosts(ctx){
  for(const id of names){
    try{await checkHost(ctx,id);await ctx.toggleMax(false)}
    catch(error){await ctx.shot('dynamic-'+id+'-failure').catch(()=>{});throw error}
  }
}

export async function checkImportedDynamicFilters(ctx){
  for(const spec of imported){
    try{await checkHost(ctx,spec.id,spec);await ctx.toggleMax(false)}
    catch(error){await ctx.shot('dynamic-'+spec.id+'-failure').catch(()=>{});throw error}
  }
}
