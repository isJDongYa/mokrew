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
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {existsSync,readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {owner,action,page,tool} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-97-standard-drawing-usage-and-user-properties.pdf';
const digest=b=>createHash('sha256').update(b).digest('hex');
export const standardPrintFixtures=[file];

export async function checkPdfStandardPrintDesktop(ctx){
    const {project,tree,savedChecklistSamples:out,host,ui,hit,activeDocument,until,resize,call,shot,openOffice,evaluate}=ctx;
    const source=join(project,file),original=readFileSync(source);
    const folder=join(project,'print-intent');
    mkdirSync(folder,{recursive:true});
    await resize(1540,980);
    await owner(ctx);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    await openOffice(file,page(1));
    const id=await activeDocument();
    const layers=async()=>{
        const {revision,dirty,cursor}=await host.runtime.dispatch('document.status',{id});
        const selection=(await tool(ctx,'document_read',{id,pdf:{scope:'layers'}})).content;
        return {revision,dirty,cursor,astRevision:selection.revision,items:selection.items};
    };
    const sample=async(selector,print)=>evaluate('(()=>{const src='+ui(selector)+';if(!src)return null;'+
        'const canvas=document.createElement("canvas");canvas.width=420;canvas.height=400;'+
        'const c=canvas.getContext("2d");c.fillStyle="#fff";c.fillRect(0,0,420,400);c.drawImage(src,0,0,420,400);const pixel=[...c.getImageData(105,240,1,1).data];'+
        'return '+(print?'pixel.every(v=>v>=249)':'pixel[0]<50&&pixel[1]>130&&pixel[2]>180&&pixel[3]===255')+' ?pixel:null})()');
    const before=await layers();
    assert.equal(before.items.length,1);
    assert.deepEqual([before.items[0].visible,before.items[0].printable],[true,false]);
    await until(()=>sample(page(1),false),'screen-only plate is visible');
    const normal=await sample(page(1),false);
    await shot('standard-97-view');
    const dialog='dialog.pdf-print-preview[open]';
    const printer=dialog+' [data-pdf-print-page="1"] img';
    const command=label=>hit(label,dialog+' .panel-toolbar '+action(label)+':enabled');
    await hit('print the current revision','.document-reading-controls:not([hidden]) '+action('打印预览'));
    await until(()=>evaluate('Boolean('+ui(printer)+'?.naturalWidth)'),'render print preview');
    const raw=await evaluate('(()=>{const src='+ui(printer)+';const c=document.createElement("canvas");c.width=420;c.height=400;const p=c.getContext("2d");p.drawImage(src,0,0,420,400);return [...p.getImageData(105,240,1,1).data]})()');
    console.log('Uncomposited preview pixel',raw);
    await shot('standard-97-ready');
    await until(()=>sample(printer,true),'screen-only plate is absent on the print surface');
    const preview=await sample(printer,true);
    await shot('standard-97-print');
    await command('导出打印版 PDF');
    const printed=join(folder,file.replace('.pdf','-print.pdf'));
    await until(()=>existsSync(printed)&&readFileSync(printed).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),
        'real exported sheets',30000);
    const bytes=readFileSync(printed);
    writeFileSync(join(out,'S03-021-print.pdf'),bytes);
    await command('关闭');
    await until(()=>sample(page(1),false),'return to unchanged screen layers');
    const after=await layers();
    assert.deepEqual(after,before);
    assert.deepEqual(readFileSync(source),original);
    assert.notEqual(digest(original),digest(bytes));
    writeFileSync(join(out,'S03-021-source.pdf'),original);
    writeFileSync(join(out,'S03-021.json'),JSON.stringify({before,after,normal,raw,preview,file,
        source:digest(original),output:digest(bytes),build:digest(readFileSync(join(tree,'tree-lock.json')))},null,2));
    console.log('PASS S03-021',JSON.stringify({normal,preview,output:digest(bytes)}));
}
