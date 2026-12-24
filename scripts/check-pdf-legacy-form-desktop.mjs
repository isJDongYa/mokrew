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
import {copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const files={fields:'pdf-73-saved-calculated-fields.pdf',fdf:'form-73-harbor-exchange.fdf',xfdf:'form-73-harbor-exchange.xfdf',
  static:'comparison-73-xfa-static-fallback.pdf',dynamic:'comparison-73-xfa-dynamic-shell.pdf',parts:'pdf-45-harbor-variable-print-parts.pdf'};
export const pdfLegacyFormFixtures=Object.values(files);

export async function checkPdfLegacyFormDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,evaluate,until,
  shot,passed,hit,valueOf,waitForForm,toggleMax,resize,project,savedChecklistSamples,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-catalog-details[open]';
  const picker='.path-picker[open]';
  const tabs=caption=>ribbon+'[role=tab][aria-label='+JSON.stringify(caption)+']';
  const button=caption=>'button[aria-label='+JSON.stringify(caption)+']:not(:disabled)';
  const edit=async()=>{
    if((await host.runtime.dispatch('document.status',{id:await activeDocument()})).mode!=='edit')
      await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(tabs('编辑'))+')'),'the editing ribbon is mounted');
  };
  const command=label=>hit('open native PDF control '+label,ribbon+button(label));
  const editTab=()=>hit('show Edit tools',tabs('编辑'));
  const formsTab=()=>hit('show form exchange tools',tabs('填写并签名'));
  const snapshot=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const fieldValues=async()=>Object.fromEntries((await snapshot()).formFields.map(field=>[field.name,field.value]));
  function copySaved(file,label) {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,label+'.pdf'));
  }
  function paint(x,y,width,height,wanted) {
    return until(()=>evaluate(`(() => {
      const canvas=${ui(paper)};
      if(!canvas?.width) return false;
      const rgba=Array.from(canvas.getContext('2d').getImageData(Math.round(${x/width}*canvas.width),Math.round(${1-y/height}*canvas.height),1,1).data);
      return rgba[3]===255 && ${JSON.stringify(wanted)}.every((channel,i)=>Math.abs(channel-rgba[i])<=3) && rgba;
    })()`),'paint an actual PDF canvas witness');
  }
  async function inspect(selector,values,stem) {
    await command('格式声明与输出意图');
    const field=modal+' '+selector;
    await until(()=>evaluate(`(() => {const row=${ui(field)}; return row && ${JSON.stringify(values)}.every(value=>row.textContent.includes(value));})()`),
      'show '+values.join(' · '));
    await shot(stem);
    await hit('close document inspection',modal+' '+button('关闭'));
  }
  const set=(label,value)=>valueOf('.form-popover input[aria-label='+JSON.stringify(label)+']',value);
  const apply=async()=>{
    await hit('commit to native PDF AST','.form-popover button[type=submit]');
    await waitForForm();
  };
  async function importData(file) {
    const before=await fieldValues();
    await formsTab();
    await command('导入表单数据');
    await hit('select local form exchange '+file,picker+' .path-picker-row[data-path='+JSON.stringify(join(project,file))+']');
    await hit('confirm form exchange file',picker+' '+button('确认'));
    await until(()=>evaluate('!'+ui(picker)),'close picker after native form data selection');
    const preview='.pdf-form-import[open]:not(.pdf-annotation-import)';
    await until(()=>evaluate(ui(preview)+'?.textContent.includes("quantity")'),'show matched fields before import');
    assert.deepEqual(await fieldValues(),before);
    await shot('form-import-preview-'+file.split('.').at(-1));
    await hit('commit the reviewed form data',preview+' footer .primary-button:not(:disabled)');
    await until(()=>evaluate('!'+ui(preview)),'close the confirmed form preview');
    return before;
  }

  await resize(1600,1000);
  await openOffice(files.fields,paper);
  const stable=await paint(42,270,460,340,[20,69,102]);
  const cached=(await snapshot()).acroForm.calculations;
  assert.equal(cached[0].value,'18.30');
  await edit();
  await editTab();
  await inspect('[data-pdf-stored-calculations]',['表单计算的保存结果','cachedTotal','18.30'],'pdf-73-stored-calculation-before-exchange');
  for (const [extension,quantity,rate] of [['fdf','7','8.10'],['xfdf','11','9.25']]) {
    const previous=await importData(files[extension]);
    await until(async()=> (await fieldValues()).quantity===quantity,'apply '+extension+' form values');
    await hit('undo '+extension+' as one native command','.office-quick-actions '+button('撤销'));
    await until(async()=> (await fieldValues()).quantity===previous.quantity,'restore previous field set');
    assert.deepEqual(await fieldValues(),previous);
    await hit('redo '+extension+' as one native command','.office-quick-actions '+button('重做'));
    await until(async()=> (await fieldValues()).quantity===quantity,'redo the full field set');
    await saveDocument();
    await reopenSavedOffice(files.fields,paper);
    assert.deepEqual(await fieldValues(),{quantity,rate,cachedTotal:'18.30'});
    assert.deepEqual((await snapshot()).acroForm.calculations,cached);
    assert.deepEqual(await paint(42,270,460,340,[20,69,102]),stable);
    await edit();
    await editTab();
    await inspect('[data-pdf-stored-calculations]',['cachedTotal','18.30'],'pdf-73-reopened-'+extension+'-stored-calculation');
    copySaved(files.fields,'pdf-73-'+extension+'-desktop-native-reopened');
  }
  await toggleMax(false);
  passed('PDF-P269','PDF-P270');

  for (const name of ['static','dynamic']) {
    await openOffice(files[name],paper);
    const witness=await paint(42,270,460,340,[20,69,102]);
    const original=(await snapshot()).acroForm.xfa;
    const terms=name==='static'?['旧式 XFA','preamble','template','datasets','postamble','静态后备页','1']
      :['旧式 XFA','XDP','此表单需要动态呈现。'];
    assert.deepEqual(original.staticPages,name==='static'?[1]:[]);
    await edit();
    await editTab();
    await inspect('[data-pdf-legacy-xfa]',terms,'pdf-73-'+name+'-xfa-support');
    await command('文档语言');
    await set('语言标记','en-GB');
    await apply();
    await saveDocument();
    await reopenSavedOffice(files[name],paper);
    assert.deepEqual((await snapshot()).acroForm.xfa,original);
    assert.equal((await snapshot()).documentLanguage,'en-GB');
    assert.deepEqual(await paint(42,270,460,340,[20,69,102]),witness);
    copySaved(files[name],'pdf-73-'+name+'-xfa-desktop-native-reopened');
    await toggleMax(false);
  }
  passed('PDF-P271','PDF-P272');

  await openOffice(files.parts,paper);
  await edit();
  await editTab();
  const parts=(await snapshot()).documentParts;
  const classes=parts.nodes.filter(row=>row.pageStart).map(row=>row.metadata);
  const row='[data-pdf-part-id="dpart:10:0"]';
  await inspect(row,['North Pier','Copies 18','Coated','Blue','Teal'],'pdf-45-print-job-classification-before');
  await command('文档部分页范围');
  await set('结束页 · North Pier','2');
  await set('起始页 · South Pier','3');
  await apply();
  await saveDocument();
  await reopenSavedOffice(files.parts,paper);
  const after=(await snapshot()).documentParts;
  assert.deepEqual(after.pageLinks.map(link=>link.partRef),['10:0','10:0','11:0']);
  assert.deepEqual(after.nodes.filter(row=>row.pageStart).map(row=>row.metadata),classes);
  await edit();
  await editTab();
  await inspect(row,['1–2','North Pier','Copies 18','Coated','Blue','Teal'],'pdf-45-print-job-classification-native-reopened');
  copySaved(files.parts,'pdf-45-print-classes-desktop-native-reopened');
  await toggleMax(false);
  passed('PDF-P312');
}
