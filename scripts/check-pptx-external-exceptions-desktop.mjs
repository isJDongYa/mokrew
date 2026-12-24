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
import { createHash } from 'node:crypto';
import { existsSync,readFileSync,writeFileSync } from 'node:fs';
import { basename,join } from 'node:path';
import { unzipSync } from 'fflate';

const malformedInputs=['dangling-slide-target','must-understand','truncated-package']
  .map(stem=>'regressions/parser-source/pptx-36-'+stem+'.pptx');

const reference='pptx-36-dispatch-package.pptx';
export const malformedPptxSamples=[...malformedInputs,reference];

export async function checkMalformedPptx(context){
  const {activeDocument,evaluate,hit,host,ui,until,shot,project,savedChecklistSamples,passed,reopenSavedOffice}=context;
  const report=[];
  const message=()=>evaluate(`[document.querySelector('#notice')?.textContent,
    document.querySelector('.document-pane')?.innerText,document.querySelector('.presentation-recovery-dialog[open]')?.innerText].filter(Boolean).join(' ')`);
  let previous='';
  for(const [index,sample] of malformedInputs.entries()){
    const name=basename(sample);
    const id='P'+(151+index);
    const path=join(project,name);
    const hash=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
    const original=hash();
    await hit('open malformed file from tree '+id,'.file-row[aria-label='+JSON.stringify(name)+']');
    if(index===2) await until(()=>evaluate('Boolean('+ui('.presentation-recovery-dialog[open]')+')'),'offer directory repair after open failure');
    let text;
    await until(async()=>Boolean((text=await message())&&text!==previous),'open diagnostic '+id);
    if(index===2)text=await evaluate(ui('.presentation-recovery-dialog[open]')+'.innerText');
    previous=text;
    console.log(id,text.slice(0,240));
    const save=await evaluate('Boolean('+ui('.document-pane .office-quick-actions button[aria-label="保存"]:not(:disabled)')+')');
    assert.equal(save,false);
    assert.equal(await evaluate('Boolean('+ui('.slide-surface')+')'),false);
    assert.equal(hash(),original);
    await shot('pptx-external-'+id+'-unavailable');
    report.push({id,sample,original,after:hash(),text,save});
  }
  const damaged=join(project,basename(malformedInputs[2]));
  const original=readFileSync(damaged);
  const dialog='.presentation-recovery-dialog[open]';
  const choose=label=>hit(label,dialog+' button[aria-label="'+label+'"]');
  const again=async()=>{
    await hit('open the damaged presentation again','.file-row[aria-label="'+basename(damaged)+'"]');
    await until(()=>evaluate('Boolean('+ui(dialog)+')'),'directory recovery offered again');
  };
  const copy=basename(damaged,'.pptx')+'-恢复副本.pptx';
  const output=join(project,copy);
  assert.equal(await evaluate('document.activeElement?.getAttribute("aria-label")'),'取消');
  await choose('取消');
  await until(()=>evaluate('!'+ui(dialog)),'cancel directory recovery');
  assert.deepEqual(readFileSync(damaged),original);
  assert.equal(existsSync(output),false);
  await again();
  await choose('恢复并另存副本');
  const picker='.path-picker[open]';
  const save=picker+' .path-picker-accept:not(:disabled)';
  await until(()=>evaluate('Boolean('+ui(save)+')'),'directory recovery save picker');
  assert.equal(await evaluate(ui(picker+' .path-picker-details input')+'.value'),copy);
  await hit('cancel save picker without writing',picker+' button[aria-label="取消"]');
  assert.equal(existsSync(output),false);
  await choose('恢复并另存副本');
  await until(()=>evaluate('Boolean('+ui(save)+')'),'directory recovery destination ready');
  await hit('write a new presentation from intact entries',save);
  await until(()=>existsSync(output),'repaired ZIP reaches disk');
  const surface='.slide-surface[data-document-page="1"]';
  await until(()=>evaluate('Boolean('+ui(surface)+')'),'open the recovered copy');
  const id=await activeDocument();
  const expected=unzipSync(readFileSync(join(project,reference)));
  const repaired=readFileSync(output),parts=unzipSync(repaired);
  assert.deepEqual(Object.keys(parts).sort(),Object.keys(expected).sort());
  const hashes={};
  for(const [key,value] of Object.entries(parts)){
    assert.deepEqual(value,expected[key],key);
    hashes[key]=createHash('sha256').update(value).digest('hex');
  }
  await context.toggleMax(true);
  await reopenSavedOffice(copy,surface);
  assert.notEqual(await activeDocument(),id);
  const overview=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{scope:'overview',detail:true}})).content.pptx;
  const title=await evaluate(ui(surface)+'.textContent');
  assert.match(title,/Dock transfer inspection/u);
  assert.equal(overview.slides.total,2);
  await shot('pptx-external-P153-recovered');
  for (const path of [damaged,output]) {
    await assert.rejects(host.runtime.dispatch('document.recoverPptx',{
      workspace:context.workspace.id,homeWorkspace:context.workspace.id,source:damaged,path,
    }),/不能覆盖文件/u);
  }
  assert.deepEqual(readFileSync(output),repaired);
  assert.deepEqual(readFileSync(damaged),original);
  if(savedChecklistSamples){
    writeFileSync(join(savedChecklistSamples,copy),repaired);
    writeFileSync(join(savedChecklistSamples,'recovered.json'),JSON.stringify({source:report[2].original,copy: createHash('sha256').update(repaired).digest('hex'),
      slides:overview.slides.total,title,parts:hashes,originalUnchanged:true,overwriteRejected:true,cancelDialog:true,cancelPicker:true},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'open-errors.json'),JSON.stringify(report,null,2)+'\n');
  }
  assert.match(report[0].text,/missing\.xml.*slide 1, id 256, Re29f6fb19e4d431a/u);
  assert.match(report[1].text,/MustUnderstand.*urn:echoink:fixture:transfer.*package\/hall\/inspection\.xml/u);
  assert.match(report[2].text,/zip|archive|压缩|损坏/iu);
  passed('P151–153 desktop open diagnostics');
}
