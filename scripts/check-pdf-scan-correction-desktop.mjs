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
import {execFileSync} from 'node:child_process';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,editReady} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-21-scan-adjustments-and-export.pdf';
export const correctionFixtures=[file];
export async function checkScanCorrection(ctx){
  const {activeDocument,host,hit,project,ui,until,evaluate,shot,valueOf,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=ctx;
  await editReady(ctx,file,1);
  const path=join(project,file),input=readFileSync(path);
  const send=async(method,args={})=>host.runtime.dispatch('document.'+method,{id:await activeDocument(),...args});
  const status=()=>send('status');
  const initial=await status();
  const view=async(view,args)=>(await send('preview',{view,...args})).content;
  const capture=()=>Promise.all([1,2,3].map(async page=>{
    const value=(await view('workbench',{page})).pages[0];
    return {page,image:value.images[0].resourceId.split(':').slice(1,3).join(':'),
      words:value.textItems.map(t=>[t.text,t.transform]),notes:value.annotations.map(a=>[a.subtype,a.contents,a.rect])};
  }));
  const before=await capture();
  assert.equal(before[0].image,before[1].image);
  const exportPage=async name=>{
    const raw=await view('scan-export',{pageNumbers:[1],mode:'page',dpi:100,template:name});
    assert.equal(raw.mimeType,'image/png');
    const data=Buffer.from(raw.base64,'base64');
    writeFileSync(join(out,name+'.png'),data);
    return data;
  };
  const original=await exportPage('scan-before');
  await assert.rejects(view('scan-prepare',{page:1,filter:{clearPaper:42}}),/Invalid paper/);
  await hit('scan controls','.document-ribbon [role=tab][aria-label="工具"]');
  await hit('correct the selected page','.document-ribbon '+action('扫描校正'));
  const panel='.pdf-scan-panel ';
  const dialog='.pdf-scan-preview[open] ';
  const control=name=>panel+'[aria-label="'+name+'"]';
  await valueOf(control('页码范围'),'1');
  await valueOf(control('去除扫描底色'),'clear');
  const expect=async filter=> (await view('scan-preview',{page:1,filter})).after;
  const expected=await expect({deskew:4.5,clearPaper:true});
  const compare=async proof=>{
    const after=dialog+'img[data-side="after"]';
    await until(()=>evaluate(ui(after)+'?.naturalWidth>0'),'paint before and after scans',30000);
    const rendered=await evaluate(ui(after)+'.src.split(",")[1]');
    assert.equal(rendered===proof,true,'only the newest correction preview can appear');
    await shot('pdf-paper-'+(proof===expected?'corrected':'tint'));
    await hit('dismiss without editing',dialog+action('关闭预览'));
    await until(()=>evaluate('!'+ui(dialog.trim())),'close scan preview');
    assert.deepEqual(await status(),initial);
    assert.deepEqual(await capture(),before);
    assert.deepEqual(readFileSync(path),input);
  };
  const tint=await expect({clearPaper:true});
  await hit('compare the neutral paper',control('预览校正'));
  await compare(tint);
  const angle=control('纠偏角度'),preview=control('预览校正');
  // Issue the requests in one input turn so the first two cannot finish
  // before their replacements are sent, even on a cached document.
  await evaluate(`(()=>{
    const angle=${ui(angle)},button=${ui(preview)};
    for(const value of ['-2','1.5','4.5']){
      angle.value=value;
      angle.dispatchEvent(new Event('input',{bubbles:true}));
      if(button.disabled)throw new Error('preview input blocked');
      button.click();
    }
  })()`);
  await compare(expected);
  await hit('correct page 1 only',control('应用到指定页'));
  await until(async()=> (await status()).cursor===1,'commit one scan adjustment',30000);
  const verify=async()=>{
    const current=await capture();
    assert.notEqual(current[0].image,before[0].image);
    assert.deepEqual(current.slice(1),before.slice(1));
    assert.deepEqual(current[0].words,before[0].words);
    assert.deepEqual(current[0].notes,before[0].notes);
    return current;
  };
  await verify();
  const fixed=await exportPage('scan-after');
  assert.notDeepEqual(fixed,original);
  const history=async(name,step)=>{
    await hit(name,'.office-quick-actions '+action(name)+':enabled');
    await until(async()=> (await status()).cursor===step,'scan history '+step);
  };
  await history('撤销',0);
  assert.deepEqual(await capture(),before);
  assert.deepEqual(await exportPage('scan-undo'),original);
  await history('重做',1);
  await verify();
  assert.deepEqual(await exportPage('scan-redo'),fixed);
  assert.deepEqual(readFileSync(path),input);
  await saveDocument();
  copyFileSync(path,join(out,file));
  await reopenSavedOffice(file,'canvas.pdf-page');
  const reopened=await verify();
  assert.deepEqual(await exportPage('scan-reopened'),fixed);
  await shot('pdf-paper-saved');
  const oracle=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON,['-c',String.raw`
import json,pymupdf as pdf,sys
def inspect(path):
 with pdf.open(path) as doc:
  page=doc[0]
  bitmap=pdf.Pixmap(doc,page.get_images()[0][0])
  assert (bitmap.width,bitmap.height)==(950,1100)
  def line(x):return min(range(190,295),key=lambda y:bitmap.pixel(x,y)[0])
  red=blue=dark=white=0
  for y in range(0,bitmap.height,3):
   for x in range(0,bitmap.width,3):
    r,g,b=bitmap.pixel(x,y)
    red+=r>max(g,b)+50
    blue+=b>max(r,g)+50
    dark+=max(r,g,b)<110
    white+=min(r,g,b)>252
  return dict(line=abs(line(180)-line(770)),dark=dark,red=red,blue=blue,white=white)
before,after=map(inspect,sys.argv[1:3])
print(json.dumps(dict(before=before,after=after)))
for path in sys.argv[3:]:
 bitmap=pdf.Pixmap(path)
 assert (bitmap.width,bitmap.height)==(850,1100)
 assert bitmap.pixel(849,1099)[-1]>0
`,join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf',file),path,join(out,'scan-before.png'),join(out,'scan-reopened.png')],{encoding:'utf8'}));
  writeFileSync(join(out,'correction.json'),JSON.stringify({before,reopened,oracle},null,2));
  console.log('Native scan pixels',oracle);
  assert.ok(oracle.before.line>=40&&oracle.after.line<=3);
  assert.ok(oracle.after.white>oracle.before.white+70000);
  for(const ink of ['dark','red','blue'])assert.ok(oracle.before[ink]>20&&oracle.after[ink]>oracle.before[ink]*.65);
}
