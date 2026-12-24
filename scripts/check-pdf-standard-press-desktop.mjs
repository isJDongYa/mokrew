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
import { hash as sha } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {existsSync,readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {owner,action,page} from './check-pdf-core-metrics-desktop.mjs';

const list=process.env.MOKREW_PDF_PRESS_FILES;
assert.ok(list,'Set MOKREW_PDF_PRESS_FILES to the JSON manifest for the fifteen print checks');
const cases=JSON.parse(readFileSync(list,'utf8'));
export const standardPressFixtures=Object.values(cases).map(x=>x.file);
assert.equal(new Set(standardPressFixtures).size,15);
assert.equal(standardPressFixtures.length,15);
const requirements={
    '021':key=>['所选年份的 PDF 版本上限 · 通过',...(key.endsWith('-rgb')?
        ['印刷内容色彩和来源 · 需修复','1 · 4:0 · 9 · f · DeviceRGB']:['印刷内容色彩和来源 · 通过'])],
    '022':()=>['印刷内容色彩和来源 · 通过','ICC 配置来源 · 通过'],
    '023':()=>['印刷内容色彩和来源 · 通过','ICC 配置来源 · 通过'],
    '024':()=>['外部印刷材料可用性 · 需修复','1 · output-intent:9:0 · External press RGB'],
    '025':()=>['外部印刷材料可用性 · 需修复','1 · 4:0 · 2 · Do · 10:0 · missing-press-graphic.pdf'],
    '026':key=>[key.endsWith('-declared')?'多通道色序 · 通过':'多通道色序 · 需修复 · 1 · 4:0 · 3 · f'],
    '027':()=>['印刷输出意图范围 · 通过','页 1','页 2'],
    '028':key=>['成品与出血边界 · '+(key.endsWith('-undersized')?'需修复':'通过'),
        '定位标记范围 · '+(key.endsWith('-misplaced')?'需修复':'通过')],
};

export async function checkPdfStandardPressDesktop(ctx){
    const {project,tree,savedChecklistSamples:out,host,ui,hit,activeDocument,until,resize,call,shot,openOffice,
        evaluate,toggleMax,valueOf}=ctx;
    const folder=join(project,'press-copies');
    mkdirSync(folder,{recursive:true});
    await resize(1536,970);
    await owner(ctx);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    const dialog='.pdf-profile-inspection[open]';
    const panel=dialog+' .pdf-profile-inspection-results[aria-busy=false]';
    const ribbon='.document-ribbon:not([hidden]) ';
    const build=sha(readFileSync(join(tree,'tree-lock.json')));
    // Start with the print proof while the workspace is still in reading mode.
    const ordered=Object.entries(cases).sort(([a],[b])=>Number(b.endsWith('-aligned'))-Number(a.endsWith('-aligned')));
    for (const [key,{file,edition,sha256}] of ordered) {
        const source=join(project,file);
        assert.equal(sha(readFileSync(source)),sha256);
        console.log('Opening',key,edition);
        await openOffice(file,page(1));
        const id=await activeDocument();
        const status=async()=>{
            const {revision,dirty}=await host.runtime.dispatch('document.status',{id});
            return {revision,dirty};
        };
        const before=await status();
        const result={file,edition,sha256,before,build};
        if(key.endsWith('-aligned')){
            const print='dialog.pdf-print-preview[open]';
            const command=label=>hit(label,print+' .panel-toolbar '+action(label)+':enabled');
            await hit('print sheets','.document-reading-controls:not([hidden]) '+action('打印预览'));
            await until(()=>evaluate('Boolean('+ui(print+' [data-pdf-print-page="1"] img')+'?.naturalWidth)'),'print preview paints');
            await shot(key+'-preview');
            await command('导出打印版 PDF');
            const path=join(folder,file.replace('.pdf','-print.pdf'));
            await until(()=>existsSync(path)&&readFileSync(path).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),
                'complete print export',30000);
            const printed=readFileSync(path);
            result.print=sha(printed);
            assert.notEqual(result.print,sha256);
            writeFileSync(join(out,key+'-print.pdf'),printed);
            await command('关闭');
        }
        assert.deepEqual(await status(),before);
        await evaluate(ui('button.document-mode[aria-label="编辑"]')+'?.click()');
        await hit('edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
        result.editor=await status();
        assert.equal(result.editor.dirty,false);
        await hit('select print profile',ribbon+action('检查 PDF 配置')+':enabled');
        const check=async(label,expected)=>{
            const selector=dialog+' select[aria-label="配置"]';
            await valueOf(selector,label);
            const read=()=>evaluate('('+ui(panel)+'?.innerText || "")');
            await until(async()=>{
                const actual=await read();
                return expected.every(check=>actual.includes(check));
            },key+' '+expected.join(', '),8000).catch(async error=>{throw Error((await read())+'\n'+error.message);});
            assert.equal(await evaluate(ui(selector)+'.value'),label);
            return read();
        };
        result.captions=await check(edition,requirements[key.slice(4,7)](key));
        await shot(key+'-inspect');
        if(key==='S06-027-page') result.alternate=await check('PDF/X-4',['印刷输出意图范围 · 需修复']);
        await hit('close print inspection',dialog+' button[aria-label="关闭"]');
        result.after=await status();
        assert.deepEqual(result.after,result.editor);
        assert.equal(sha(readFileSync(source)),sha256);
        writeFileSync(join(out,key+'-desktop.json'),JSON.stringify(result,null,2));
        console.log('PASS',key);
        await toggleMax(false);
    }
}
