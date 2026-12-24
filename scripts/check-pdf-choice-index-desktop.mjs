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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {owner,tool,stage,page,action} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-duplicate-choice-36dcc641ca5b10.pdf';
export const choiceIndexFixtures=[file];
export async function checkChoiceIndex(ctx) {
    const {host,project,openOffice,reopenSavedOffice,activeDocument,resize,hit,until,ui,evaluate,
        mouseClick,shot,saveDocument,savedChecklistSamples:out}=ctx;
    const path=join(project,file);
    const disk=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
    const report={file,original:disk(),steps:[]};
    const history=redo=>hit(redo?'redo':'undo','.office-quick-actions '+action(redo?'重做':'撤销')+':enabled');
    const selector=stage(1)+' .pdf-page-widget select[aria-label="status"]';
    const inspector='.office-form-row select[aria-label="status"]';
    const fill=async()=>{
        await hit('enable editing','button.document-mode[aria-label="编辑"]');
        await hit('form tools','.document-ribbon [role=tab][aria-label="填写并签名"]');
        await hit('fill','.document-ribbon '+action('填写字段')+':enabled');
        await until(()=>evaluate('Boolean('+ui(selector)+')'),'status widget');
    };
    const inspect=async(label,index)=>{
        const id=await activeDocument();
        const expected=['First priority','Second priority'][index];
        const read=async()=>(await tool(ctx,'document_read',{id,pdf:{scope:'fields',limit:100}})).content;
        const active=await until(async()=>{
            const data=await read();
            const f=data.items.find(row=>row.name==='status');
            if (f?.selectedIndexes?.[0]===index && f.value==='P')return {f,revision:data.revision};
        },label+' Agent index');
        assert.deepEqual(active.f.selectedIndexes,[index]);
        assert.equal(active.f.options[index].displayValue,expected);
        await until(()=>evaluate(ui(selector)+'?.selectedOptions[0]?.text==='+JSON.stringify(expected)),label+' widget label');
        await until(()=>evaluate(ui(inspector)+'?.selectedOptions[0]?.text==='+JSON.stringify(expected)),label+' inspector label');
        const state=await host.runtime.dispatch('document.status',{id});
        const step={label,id,index,caption:expected,revision:active.revision,cursor:state.cursor,disk:disk(),
            dirty:state.dirty,value:active.f.value};
        report.steps.push(step);
        writeFileSync(join(out,'choice-index.json'),JSON.stringify(report,null,2));
        console.log(label,step.caption,step.cursor);
        return step;
    };
    await resize(1640,1000);
    await owner(ctx);
    await openOffice(file,page(1));
    await fill();
    const start=await inspect('initial',0);
    await mouseClick(selector);
    await shot('duplicate-options');
    await hit('the other label','[role="menuitemradio"][aria-label="Second priority"]');
    const next=await inspect('selected',1);
    assert.equal(next.cursor,start.cursor+1);
    await history(false);
    await inspect('undo',0);
    await history(true);
    await inspect('redo',1);
    assert.ok(report.steps.every(s=>s.disk===report.original));
    await shot('duplicate-selected');
    await saveDocument();
    copyFileSync(path,join(out,'choice-saved.pdf'));
    await reopenSavedOffice(file,page(1));
    await fill();
    const cold=await inspect('reopened',1);
    assert.notEqual(cold.id,start.id);
    assert.notEqual(cold.disk,report.original);
    await shot('duplicate-reopened');
    // The inspector uses the platform's native select. Exercise its own change
    // handler separately from the page popup in this background window.
    await evaluate('(()=>{const s='+ui(inspector)+'; s.focus(); const next=[...s.options].find(o=>o.text==="First priority");'+
        's.selectedIndex=next.index; s.dispatchEvent(new Event("input",{bubbles:true})); s.dispatchEvent(new Event("change",{bubbles:true}))})()');
    await inspect('inspector-first',0);
    await history(false);
    await inspect('inspector-undo',1);
    await history(true);
    await inspect('inspector-redo',0);
    await saveDocument();
    copyFileSync(path,join(out,'choice-inspector.pdf'));
    await reopenSavedOffice(file,page(1));
    await fill();
    await inspect('inspector-reopened',0);
}
