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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {spawn} from 'node:child_process';
import {once} from 'node:events';
import {createInterface} from 'node:readline';
import {owner,tool,page,stage} from './check-pdf-core-metrics-desktop.mjs';

export const archivalTextFixtures=['27fa5afb0844b8','975c7f897ee9e3'].map(hash=>'pdf-archive-unicode-'+hash+'.pdf');
export async function checkArchivalText(ctx) {
    const {ui,until,shot,resize,openOffice,evaluate,activeDocument,hit,project,savedChecklistSamples:out}=ctx;
    const report=[];
    const helper=process.env.MOKREW_PDF_MACOS_AX_HELPER;
    assert.ok(helper);
    const results='.pdf-profile-inspection[open] .pdf-profile-inspection-results[aria-busy=false]';
    await resize(1420,895);
    for(const [i,file] of archivalTextFixtures.entries()){
        if(i)await ctx.toggleMax(false);
        await owner(ctx);
        await openOffice(file,page(1));
        const source=createHash('sha256').update(readFileSync(join(project,file))).digest('hex');
        assert.ok(file.includes(source.slice(0,14)));
        const id=await activeDocument();
        const meta=(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:1}})).content;
        const target=i?'dc':'doc';
        assert.equal(meta.items[0].text,target);
        const selector=stage(1)+' .pdf-text span';
        const span='[...document.querySelectorAll('+JSON.stringify(selector)+')].find(e=>e.textContent==='+JSON.stringify(target)+')';
        await until(()=>evaluate('Boolean('+span+')'),'native text run');
        const clip=spawn(helper,['--test-clipboard',target],{stdio:['pipe','pipe','inherit']});
        const done=once(clip,'close');
        const stdout=createInterface({input:clip.stdout})[Symbol.asyncIterator]();
        const message=()=>Promise.race([stdout.next().then(r=>r.value),new Promise((_,reject)=>{
            setTimeout(()=>reject(new Error('macOS pasteboard unavailable')),5000).unref();
        })]);
        try {
            assert.equal(await message(),'ready clipboard');
            const selected=await evaluate("(()=>{const e="+span+";e.scrollIntoView({block:'center'});const r=document.createRange();"+
                "r.selectNodeContents(e);getSelection().removeAllRanges();getSelection().addRange(r);"+
                "window.archivalCopy=null;document.addEventListener('copy',e=>window.archivalCopy={text:e.clipboardData.getData('text/plain'),trusted:e.isTrusted},{once:true});"+
                "return getSelection().toString()})()");
            assert.equal(selected,target);
            const key={key:'c',code:'KeyC',modifiers:4,windowsVirtualKeyCode:67};
            await ctx.call('Input.dispatchKeyEvent',{type:'keyDown',...key,commands:['copy']});
            await ctx.call('Input.dispatchKeyEvent',{type:'keyUp',...key});
            assert.deepEqual(await evaluate('window.archivalCopy'),{text:target,trusted:true});
            await until(async()=>{clip.stdin.write(target+'\n');return (await message())==='matched clipboard'},'confirm actual macOS pasteboard');
        } finally {
            clip.stdin.end('stop\n');
            assert.equal((await done)[0],0);
        }
        if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))
            await hit('edit the selected archival copy','button.document-mode[aria-label="编辑"]');
        await until(()=>evaluate('!!'+ui('.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]')),
            'mount the PDF editing ribbon after changing modes');
        await until(()=>evaluate(`(()=>{
            const button=${ui('.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]')},
                box=button?.getBoundingClientRect();
            return !!box?.width&&button.contains(document.elementFromPoint(box.left+box.width/2,box.top+box.height/2)) ||
                !!${ui('.document-ribbon .office-tab-overflow')}?.offsetWidth;
        })()`),'wait for the actual ribbon target');
        await hit('edit tools','.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]');
        await hit('inspect profile','.document-ribbon:not([hidden]) button[aria-label="检查 PDF 配置"]');
        const text=await until(async()=>{
            const text=await evaluate(ui(results)+'?.textContent');
            return text?.includes('字形与 Unicode 映射 · '+(i?'需修复':'通过'))&&text;
        },'display mapping check');
        if(i)assert.ok(text.includes('15:0 · 14:0 · 9 · <02>'));
        report.push({file,source,clipboard:target,copy:await evaluate('window.archivalCopy'),run:meta.items[0].sourceCodes,results:text});
        writeFileSync(join(out,'archive-copy.json'),JSON.stringify(report,null,2));
        await shot('archive-copy-'+i);
        await hit('close report','.pdf-profile-inspection[open] button[aria-label="关闭"]');
    }
}
