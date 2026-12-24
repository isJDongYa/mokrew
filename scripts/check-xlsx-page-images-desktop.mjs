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
import {finishedOutput} from './print-download.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {getDocument,OPS} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';

export const pageImagesFixtures=['xlsx-97-native-worksheet-images.xlsx'];
export async function checkPageImages(ctx) {
  const source=pageImagesFixtures[0];
  const {status,select,click,wait,button,menu,ui,call,evaluate,until,shot,preview}=await homeTools(ctx,'page-images',source);
  const {host,project,valueOf,savedChecklistSamples}=ctx;
  const dialog='.spreadsheet-print-preview';
  const paper=dialog+' .sheet-paper-surface';
  const exportButton=dialog+' '+button('导出 PDF')+':not(:disabled)';
  const scope=dialog+' select[aria-label="打印范围"]';
  const hash=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
  const input=join(project,source);
  const stamp=async()=>({revision:(await status()).revision,sha256:hash(input),
    ast:(await preview('xlsx-agent-ast',{pinAst:true,selector:{scope:'sheet',sheetId:'workbook:sheet:1'}})).astStamp});
  const initial=await stamp();
  await select('A1:C3');
  await click('.document-ribbon:not([hidden]) .office-file-menu');
  await click(menu('打印设置'));
  await wait(exportButton);
  const sets={};
  for(const [mode,count] of [['sheet',1],['workbook',2],['selection',1]]) {
    if(mode!=='sheet')await valueOf(scope,mode);
    await until(()=>evaluate(`Boolean(${ui(exportButton)}) && document.querySelectorAll('${paper}').length===${count} && ${ui(scope)}.value==='${mode}'`),'scope '+mode);
    const picture=paper+' .worksheet-cell-image';
    await until(()=>evaluate(ui(picture)+'?.naturalWidth>0'),'picture in '+mode);
    const layout=await evaluate(`Array.from(document.querySelectorAll('${paper}'),p=>({sheet:p.dataset.sheet,
      width:p.offsetWidth,height:p.offsetHeight,pixels:Array.from(p.querySelectorAll('img'),im=>[im.naturalWidth,im.naturalHeight]),
      cells:Array.from(p.querySelectorAll('td[title]'),cell=>cell.title)}))`);
    console.log(mode,JSON.stringify(layout).slice(0,420));
    assert.equal(layout[0].sheet,'Image inventory');
    if(mode==='workbook')assert.equal(layout[1].sheet,'Evidence ledger');
    if(mode==='selection')assert.deepEqual(layout[0].cells,['A1','B1','C1','A2','B2','C2','A3','B3','C3']);
    await shot('print-images-'+mode);
    const folder=join(project,'print-images-'+mode);
    mkdirSync(folder,{recursive:true});
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    const path=join(folder,source.replace(/\.xlsx$/u,'.pdf'));
    await click(exportButton);
    await until(()=>finishedOutput(path),mode+' PDF on disk',30000);
    const id=(await host.runtime.dispatch('document.open',{path})).id;
    const pages=(await host.runtime.dispatch('document.preview',{id,view:'text'})).content.pages;
    assert.equal(pages.length,count);
    assert.match(pages[0].text,/Survey station photos/i);
    if(mode==='workbook'){
      // The ledger has adjacent occupied cells. Each stays cropped to its authored width.
      assert.match(pages[1].text,/Unaffected.*Identity[\s\S]*D5[\s\S]*Photograp.*Survey rec/u);
      const ledger=await preview('xlsx-agent-ast',{selector:{scope:'cell',sheetId:'workbook:sheet:2',cell:'A3'}});
      assert.equal(ledger.xlsx.cell.value,'Photographer');
    }
    if(mode==='selection')assert.doesNotMatch(pages[0].text,/Original position/);
    const verify=getDocument({data:new Uint8Array(readFileSync(path)),useSystemFonts:true});
    const pdf=await verify.promise;
    assert.equal(pdf.numPages,count);
    const output=[];
    for(let i=0;i<count;i++){
      const page=await pdf.getPage(i+1);
      const ops=await page.getOperatorList();
      const bitmaps=ops.fnArray.filter(n=>n===OPS.paintImageXObject||n===OPS.paintInlineImageXObject).length;
      if(i===0)assert.ok(bitmaps>=1,mode+' embeds the cell image');
      const [w,h]=page.view.slice(2);
      assert.ok(Math.abs(w/layout[i].width-.75)<.005 && Math.abs(h/layout[i].height-.75)<.005);
      output.push({bitmaps,w,h,text:pages[i].text});
    }
    await verify.destroy();
    sets[mode]={layout,output,sha256:hash(path)};
    if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,'images-'+mode+'.pdf'));
    assert.deepEqual(await stamp(),initial);
  }
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await click(dialog+' '+button('关闭'));
  const end=await stamp();
  assert.deepEqual(end,initial);
  assert.equal(sets.sheet.output[0].text,sets.workbook.output[0].text);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'page-images.json'),JSON.stringify({source,initial,end,sets},null,2));
}
