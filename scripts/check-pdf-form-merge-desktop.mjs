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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const destination = 'pdf-89-native-form-destination.pdf';
const source = 'comparison-89-native-form-source.pdf';
const imported = 'Intake (3).Code';
export const pdfFormMergeFixtures = [destination,source];

export async function checkPdfFormMergeDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const original = readFileSync(join(project,source));
  const document = '.document-ribbon:not([hidden])';
  const button = label => `button[aria-label=${JSON.stringify(label)}]`;
  const tab = label => document+` [role=tab][aria-label=${JSON.stringify(label)}]`;
  const pageCanvas = page => `.pdf-stage[data-page="${page}"] canvas.pdf-page`;
  const picker = '.path-picker[open]';
  const state = async page => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const namesAndValues = async () => (await state(1)).formFields.filter(field=>field.type==='Tx').map(field=>[field.name,field.value]);
  await resize(1440,940);
  await openOffice(destination,pageCanvas(1));
  await hit('enable PDF native editing',button('编辑')+'.document-mode');
  await hit('open the page ribbon',tab('页面'));
  await hit('merge a second original form PDF',document+' '+button('合并 PDF 文件'));
  await hit('choose the other PDF with colliding field names', picker+' .path-picker-row[data-path='+JSON.stringify(join(project,source))+']');
  await hit('merge that complete PDF',picker+' '+button('确认')+':not(:disabled)');
  const preview='dialog.pdf-page-import-preview[open]';
  const proposed=preview+' .pdf-page-import-field-rename';
  await until(()=>evaluate(ui(proposed)+'?.textContent.includes("Intake → Intake (3)") && Boolean('+ui(preview+' [data-destination="2"] img')+')'),
    'show the exact conflicting field rename alongside the real source thumbnail');
  assert.equal((await state(1)).pageCount,1);
  await shot('pdf-native-merge-preview-field-rename-and-page');
  await hit('confirm the actual proposed merge',preview+' '+button('确认页面变更')+':enabled');
  await until(async()=> (await state(2)).pageCount===2,'the real second native page is included');
  const originalState=[['Intake.Code','ORIGINAL-CODE'],['Intake (2).Code','RESERVED-CODE'],[imported,'IMPORT-CODE']];
  assert.deepEqual(await namesAndValues(),originalState);
  await hit('select the just-imported form page','.office-nav [data-office-pdf-page="2"]');
  await until(()=>evaluate(`(() => {
    const sample = ${ui(pageCanvas(2))};
    if (!sample?.width) return false;
    const [r,g,b,a] = sample.getContext('2d').getImageData(Math.round(sample.width*.03),Math.round(sample.height*.03),1,1).data;
    return r>40 && r<60 && g>110 && g<140 && b>50 && b<79 && a===255;
  })()`),'paint the green header of the real imported page');
  await hit('show the native AcroForm widgets',tab('填写并签名'));
  await hit('open current form field values', document+' '+button('填写字段'));
  const input = '.office-properties input[aria-label='+JSON.stringify(imported)+']';
  await until(()=>evaluate(`${ui(input)}?.value==='IMPORT-CODE'`),'the separate imported field inspector shows its own value');
  await valueOf(input,'NEW-IMPORTED-VALUE');
  await until(async()=> (await namesAndValues()).at(-1)?.[1]==='NEW-IMPORTED-VALUE','editing a merged field writes its native value');
  await shot('checklist-pdf-89-imported-field-independent');
  const reset = '.pdf-stage[data-page="2"] '+button('重置表单 · ClearCode (2)');
  await hit('execute the imported field reset on the imported page',reset);
  const final = [['Intake.Code','ORIGINAL-CODE'],['Intake (2).Code','RESERVED-CODE'],[imported,'IMPORT-DEFAULT']];
  await until(async()=> JSON.stringify(await namesAndValues())===JSON.stringify(final),'imported reset changes only its remapped field');
  await saveDocument();
  await reopenSavedOffice(destination,pageCanvas(1));
  assert.deepEqual(await namesAndValues(),final);
  assert.equal((await state(2)).pageCount,2);
  assert.deepEqual(readFileSync(join(project,source)),original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,destination),join(savedChecklistSamples,'pdf-89-ui-merged-forms-reopened.pdf'));
  }
  passed('PDF-E119');
}
