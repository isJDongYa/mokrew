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
import {action,editReady,tool} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep} from './check-pdf-local-desktop.mjs';

const source='pdf-25-release-review-redaction-marks.pdf';
export const pdfVisualEraseFixtures=[source];
export async function checkVisualErase(ctx) {
  const {evaluate,ui,until,project,activeDocument,call,shot,hit,valueOf,saveDocument,reopenSavedOffice,savedChecklistSamples:dir}=ctx;
  const original=readFileSync(join(project,source));
  const before=join(dir,'before.pdf'),after=join(dir,'after.pdf');
  writeFileSync(before,original);
  await editReady(ctx,source,1);
  const read=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content.items.map(i=>i.text);
  const initial=await read();
  assert.match(initial.join(' '),/HARBOR PRIVATE ALPHA/);
  const stage='.pdf-stage[data-page="1"]';
  const dialog='.pdf-visual-erase[open] ';
  const toggle=dialog+'input[type=checkbox]';
  const colour=dialog+'input[type=color]';
  const submit=dialog+action('覆盖选区')+':enabled';
  const begin=async(left,top,right,bottom)=>{
    await until(()=>evaluate('!!'+ui(stage+' canvas.pdf-page')),'wait for live page after redraw');
    await hit('erase a visible area','.document-ribbon '+action('擦除区域')+':enabled');
    await until(()=>evaluate('!!'+ui('[data-pdf-drawing="capture-area"]')),'select native rectangle');
    const box=await evaluate(ui(stage)+'.getBoundingClientRect().toJSON()');
    const send=(type,x,y)=>call('Input.dispatchMouseEvent',{type,x:box.left+box.width*x/612,y:box.top+box.height*y/792,
      button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
    console.log('drag bounds',box,await evaluate('document.elementFromPoint('+ (box.left+box.width*left/612)+','+(box.top+box.height*top/792)+')?.outerHTML.substring(0,200)'));
    await send('mousePressed',left,top);await send('mouseMoved',right,bottom);await send('mouseReleased',right,bottom);
    await until(()=>evaluate('!!'+ui(submit)),'preview selected cover and sample').catch(async error=>{
      console.log('drawing',await evaluate('document.querySelector("[data-pdf-drawing]")?.dataset.pdfDrawing'),await evaluate('document.querySelector("dialog[open]")?.textContent'));
      await shot('pdf-erase-drag-stalled');
      throw error;
    });
    assert.equal(await evaluate(ui(toggle)+'.checked'),true);
    assert.equal(await evaluate(ui(colour)+'.disabled'),true);
    const message=await evaluate(ui(dialog+'p')+'.textContent');
    assert.match(message,/只在本页选区.*不会删除.*原内容仍可提取.*未经脱敏.*标记待遮盖区域/u);
    console.log('scope and sample',message,await evaluate(ui(colour)+'.value'));
    return evaluate(ui(colour)+'.value');
  };
  const commit=async n=>{
    await hit('add a page vector and keep underlying text',submit);
    await until(()=>evaluate('!'+ui(dialog.trim())),'close after native cover');
    await until(async()=>(await ctx.host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor===n,'one AST edit');
    assert.deepEqual(await read(),initial);
    await historyStep(ctx,'撤销',n-1);
    assert.deepEqual(await read(),initial);
    await historyStep(ctx,'重做',n);
    assert.deepEqual(await read(),initial);
  };
  assert.equal(await begin(49,194,115,221),'#ffffff');
  await hit('manual cover',toggle);await valueOf(colour,'#e6f1fd');
  await shot('pdf-neighbouring-private-record-warning');
  await commit(1);
  const measured=await begin(84,438,164,493);
  assert.match(measured,/^#eac87d$/i);
  await hit('disable sampling',toggle);await valueOf(colour,'#335599');
  await hit('resume edge colour',toggle);
  assert.equal(await evaluate(ui(colour)+'.value'),measured);
  await hit('recover manual choice',toggle);assert.equal(await evaluate(ui(colour)+'.value'),'#335599');
  await hit('use sampled colour',toggle);
  await shot('pdf-sample-background');
  await commit(2);
  assert.deepEqual(readFileSync(join(project,source)),original);
  await saveDocument();await reopenSavedOffice(source,'canvas.pdf-page');
  assert.deepEqual(await read(),initial);
  copyFileSync(join(project,source),after);
  await shot('pdf-covers-reopened');
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import sys,pymupdf
from PIL import Image,ImageChops
a,b=(pymupdf.open(x) for x in sys.argv[1:])
def view(p):
 pix=p.get_pixmap(matrix=pymupdf.Matrix(2,2))
 return Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
assert a.page_count==b.page_count==3
for i in range(a.page_count):
 before,after=view(a[i]),view(b[i])
 assert a[i].get_text()==b[i].get_text()
 diff=ImageChops.difference(before,after)
 if i==0:
  rects=b[i].get_drawings()[-2:]
  for r,expected in zip(rects,[(49,194,115,221),(84,438,164,493)]):
   box=tuple(r['rect'])
   print('cover in points',box,r['fill'])
   assert max(abs(x-y) for x,y in zip(box,expected))<2.5
   diff.paste((0,0,0),tuple(round(2*x)+d for x,d in zip(box,[-2,-2,2,2])))
  for item,xy,rgb in zip(rects,[(146,410),(256,932)],[(230,241,253),(234,200,125)]):
   channels=[value*255 for value in item['fill']]
   assert tuple(round(v) for v in channels)==rgb
   # The independent reader truncates each channel at its 8-bit raster boundary.
   assert after.getpixel(xy)==tuple(int(v) for v in channels)
   print('RGB and independent raster',rgb,after.getpixel(xy))
  assert 'HARBOR PRIVATE ALPHA' in b[i].get_text()
 assert not diff.getbbox(),(i,diff.getbbox())
`,before,after],{encoding:'utf8'}));
}
