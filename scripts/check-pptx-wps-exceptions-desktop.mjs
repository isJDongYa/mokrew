import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync } from 'node:fs';
import { basename,join } from 'node:path';

export const malformedPptxSamples=['dangling-slide-target','must-understand','truncated-package']
  .map(stem=>'regressions/parser-source/pptx-36-'+stem+'.pptx');

export async function checkMalformedPptx(context){
  const {evaluate,hit,ui,until,shot,project,savedChecklistSamples,passed}=context;
  const report=[];
  const message=()=>evaluate(`[document.querySelector('#notice')?.textContent,
    document.querySelector('.document-pane')?.innerText].filter(Boolean).join(' ')`);
  let previous='';
  for(const [index,sample] of malformedPptxSamples.entries()){
    const name=basename(sample);
    const id='P'+(151+index);
    const path=join(project,name);
    const hash=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
    const original=hash();
    await hit('open malformed file from tree '+id,'.file-row[aria-label='+JSON.stringify(name)+']');
    let text;
    await until(async()=>Boolean((text=await message())&&text!==previous),'open diagnostic '+id);
    previous=text;
    console.log(id,text.slice(0,240));
    const save=await evaluate('Boolean('+ui('.document-pane .office-quick-actions button[aria-label="保存"]:not(:disabled)')+')');
    assert.equal(save,false);
    assert.equal(await evaluate('Boolean('+ui('.slide-surface')+')'),false);
    assert.equal(hash(),original);
    await shot('pptx-wps-'+id+'-unavailable');
    report.push({id,sample,original,after:hash(),text,save});
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'open-errors.json'),JSON.stringify(report,null,2)+'\n');
  assert.match(report[0].text,/missing\.xml.*slide 1, id 256, Re29f6fb19e4d431a/u);
  assert.match(report[1].text,/MustUnderstand.*urn:echoink:fixture:transfer.*package\/hall\/inspection\.xml/u);
  assert.match(report[2].text,/zip|archive|压缩|损坏/iu);
  passed('P151–153 desktop open diagnostics');
}
