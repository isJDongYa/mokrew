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
import {existsSync,mkdirSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
export const pdfCoreCoordinatesFixtures=['pdf-47-viewport-physical-scale.pdf','pdf-ui-negative-origin-quarter-turns-20261210.pdf'];
const page=n=>'.pdf-stage[data-page="'+n+'"]:not([hidden])';
const canvas=n=>page(n)+' canvas.pdf-page';
const reader='.document-reading-controls:not([hidden])';
const apply=([a,b,c,d,e,f],[x,y])=>[a*x+c*y+e,b*x+d*y+f];
const distance=(a,b)=>Math.max(Math.abs(a[0]-b[0]),Math.abs(a[1]-b[1]));

export async function checkPdfCoreCoordinatesDesktop(ctx) {
  const {openOffice,resize,project,call,hit,until,evaluate,ui,shot,savedChecklistSamples,
    valueOf,activeDocument,host,workspace,firstChat,selectChat,rail}=ctx;
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {pdfPageSurfaceTransforms:surface}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/geometry/pdfPageGeometry.js')));
  const downloads=join(project,'coordinate-output');
  mkdirSync(downloads,{recursive:true});
  const dest=savedChecklistSamples??downloads;
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  await resize(1536,980);
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')')) await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'find local session');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  const observations=[];
  for(const [index,file] of pdfCoreCoordinatesFixtures.entries()){
    const original=readFileSync(join(project,file));
    if(index)await ctx.toggleMax(false);
    await openOffice(file,canvas(1));
    const id=await activeDocument();
    const count=index?2:3;
    for(let n=1;n<=count;n++){
      let r=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,session:firstChat.id,
        name:'document_read',input:{id,pdf:{scope:'text',page:n,glyphDetails:true}}});
      if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
      assert.ok(r.ok,r.text);
      const {items,coverage:[p]}=JSON.parse(r.text).content;
      const run=items.find(row=>row.sourceType==='native');
      assert.ok(run);
      await valueOf(reader+' input[type=number]',String(n));
      const [x,y,u,v]=p.cropBox;
      const base=apply(p.pageToUser,[run.x,run.y]);
      const points=[[x,y],[x,v],[u,y],[u,v],[(x+u)/2,(y+v)/2],base];
      const tests=[];
      for(const scale of [75,135]){
        await valueOf(reader+' input[data-zoom]',String(scale));
        const measured=await until(()=>evaluate(`(()=>{
          const sheet=${ui(canvas(n))};
          const span=[...document.querySelectorAll(${JSON.stringify(page(n)+' .pdf-text span')})].find(s=>s.textContent===${JSON.stringify(run.text)});
          const width=sheet?.getBoundingClientRect().width;
          if(!span||!width||!sheet.width||Math.abs(width-${p.width*scale/75})>1.1)return;
          const box=sheet.getBoundingClientRect(),css=getComputedStyle(span);
          return {left:box.left,top:box.top,width,height:box.height,pixels:[sheet.width,sheet.height],
            baseline:[box.left+parseFloat(css.left),box.top+parseFloat(css.top)+parseFloat(css.fontSize)]};
        })()`),'measure the rotated page and its actual CSS text baseline '+file+' '+n+' '+scale);
        const {left,top,width,height,baseline,pixels}=measured;
        const css=surface(p,width,height,undefined,left,top);
        const device=surface(p,...pixels);
        const baselineError=distance(apply(css.userToSurface,base),baseline);
        assert.ok(baselineError<1.1,JSON.stringify({run:run.text,measured,base,baselineError}));
        const error=Math.max(...points.flatMap(pt=>[css,device].map(m=>distance(apply(m.surfaceToUser,apply(m.userToSurface,pt)),pt))));
        assert.ok(error<1e-6);
        tests.push({scale,measured,baselineError,error});
      }
      observations.push({file,n,rotation:p.rotation,expected:[p.width,p.height],base,points,tests});
      await shot('pdf-k061-'+index+'-'+n);
    }
    const dialog='dialog.pdf-print-preview[open]';
    await hit('print current rotated pages',reader+' button[aria-label="打印预览"]');
    const exportButton=dialog+' button[aria-label="导出打印版 PDF"]:enabled';
    await until(()=>evaluate('Boolean('+ui(exportButton)+') && Boolean('+ui(dialog+' img')+'?.naturalWidth)'),'prepare actual-size sheets');
    await hit('export coordinate witness',exportButton);
    const temp=join(downloads,file.replace('.pdf','-print.pdf'));
    await until(()=>existsSync(temp)&&readFileSync(temp).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),'wait for print output',30000);
    const printed=join(dest,'scale-'+index+'.pdf');
    renameSync(temp,printed);
    const sizes=JSON.parse(execFileSync('python3',['-c',
      'import pymupdf,sys,json; d=pymupdf.open(sys.argv[1]);print(json.dumps([[p.rect.width,p.rect.height] for p in d]))',printed],{encoding:'utf8'}));
    assert.equal(sizes.length,count);
    for (const o of observations.filter(o=>o.file===file)){
      o.print=sizes[o.n-1];
      o.printError=distance(o.expected,o.print);
      assert.ok(o.printError<1.1,JSON.stringify([file,o.n,o.expected,o.print]));
    }
    await hit('close print preview',dialog+' .panel-toolbar button[aria-label="关闭"]');
    assert.deepEqual(original,readFileSync(join(project,file)));
    writeFileSync(join(dest,'coordinates.json'),JSON.stringify(observations,null,2));
  }
  assert.equal(new Set(observations.map(x=>x.rotation)).size,4);
  await call('Page.setDownloadBehavior',{behavior:'default'});
  console.log('PDF-K-061 actual screen and print sizes verified for '+observations.length+' pages at two zoom levels');
}
