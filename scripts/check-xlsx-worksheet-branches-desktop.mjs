import assert from 'node:assert/strict';
import {existsSync,readFileSync,mkdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {unzipSync,strFromU8} from 'fflate';

const controls=process.env.MOKREW_XLSX_BRANCH_GUARD?.split(',')??[];
export const branchFixtures=['xlsx-39-strict-calibration-schema.xlsx','xlsx-39-transitional-calibration-schema.xlsx',...controls];
export async function checkWorksheetBranches({openOffice,resize,gridValue,until,hit,ui,evaluate,call,project,shot,toggleMax,savedChecklistSamples}) {
  const panel='另存为兼容副本',dialog='dialog[open][aria-label="'+panel+'"]';
  const button=label=>' button[aria-label="'+label+'"]';
  const checkbox=dialog+' input[type=checkbox]',save=dialog+button('保存副本');
  const output=join(project,'grid-copies');
  mkdirSync(output,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  await resize(1376,888);
  for(const file of branchFixtures) {
    const family=file.split('-')[2];
    const before=readFileSync(join(project,file));
    await openOffice(file,'.worksheet-grid');
    await gridValue('Calibration','B4','14');
    if(!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')'))
      await hit('edit workbook','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui('.worksheet-formula-editing')+')'),'editable grid');
    await hit('open file menu','.document-ribbon .office-file-menu');
    await hit('preview the External copy','.sheet-file-panel'+button(panel));
    await until(()=>evaluate(ui(dialog)+'?.textContent.includes("Calibration!A1, A3, B3, A4, B4")'),'the five affected positions');
    if(controls.includes(file)){
      const text=await evaluate(ui(dialog)+'.textContent');
      assert.match(text,/回退分支 Calibration!H9/u);
      assert.match(text,/无法安全展开/u);
      assert.equal(await evaluate(ui(save)+'.disabled'),true);
      await shot('xlsx-branch-blocked-'+family);
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,family+'.txt'),text);
      await hit('cancel export',dialog+button('取消'));
      assert.deepEqual(readFileSync(join(project,file)),before);
      await gridValue('Calibration','B4','14');
      await toggleMax(false);
      continue;
    }
    await until(()=>evaluate(ui(dialog)+'?.textContent.includes("5 个单元格")'),'number of affected cells');
    assert.match(await evaluate(ui(dialog)+'.textContent'),/Calibration/);
    assert.match(await evaluate(ui(dialog)+'.textContent'),/移除访问权限信息/);
    assert.equal(await evaluate(ui(save)+'.disabled'),true);
    await hit('allow projection',checkbox);
    assert.equal(await evaluate(ui(save)+'.disabled'),false);
    await hit('refresh resets approval',dialog+button('重新检查'));
    await until(()=>evaluate(ui(dialog)+'?.textContent.includes("5 个单元格")'),'preview after refresh');
    assert.equal(await evaluate(ui(checkbox)+'.checked'),false);
    assert.equal(await evaluate(ui(save)+'.disabled'),true);
    await shot('xlsx-branch-preview-'+family);
    await hit('accept active data only in copy',checkbox);
    await hit('save independent External copy',save);
    const path=join(output,file.replace('.xlsx','（兼容副本）.xlsx'));
    await until(()=>existsSync(path),'downloaded copy');
    const bytes=readFileSync(path);
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,family+'.xlsx'),bytes);
    assert.doesNotMatch(strFromU8(unzipSync(bytes)['xl/worksheets/locked.xml']),/AlternateContent/);
    const b=open(file,bytes,{preview:false});
    try{
      const sheet=b.ast().worksheets.get('workbook:sheet:1');
      assert.equal(sheet.cells.length,5);
      assert.equal(sheet.protection.sheet,true);
      assert.equal(sheet.cells.find(c=>c.reference==='B4').content.value,14);
      assert.equal(b.ast().source.standard.profile,family);
    }finally{b.close();}
    assert.deepEqual(readFileSync(join(project,file)),before);
    await gridValue('Calibration','B4','14');
    await toggleMax(false);
  }
}
