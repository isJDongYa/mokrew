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
import { hash } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,editReady} from './check-pdf-core-metrics-desktop.mjs';

const tagged='pdf-61-native-tagged-copy-and-reading-order.pdf',mixed='pdf-27-rotated-text-and-native-ocr-redaction.pdf',
  column='pdf-core-mokrew-k102-fragments-20261214-a62c.pdf';
export const wordFixtures=[tagged,mixed,column];
export async function checkWordOutput(ctx){
  const {activeDocument,call,evaluate,hit,host,openOffice,project,savedChecklistSamples:out,shot,toggleMax,ui,until,valueOf}=ctx;
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  const popup='dialog.pdf-text-output[open] ',select=name=>popup+'[aria-label="'+name+'"]';
  const save=select('下载 TXT')+':enabled';
  const proof=[];
  for(const [file,tag,pages] of [[tagged,'61',[1,2,3,4]],[mixed,'27',[2]],[column,'column',[6]]]){
    const original=readFileSync(join(project,file));
    if(file===tagged)await editReady(ctx,file,1);
    else {
      await toggleMax(false);
      await openOffice(file,'canvas.pdf-page');
      if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))
        await hit('edit','button.document-mode[aria-label="编辑"]');
    }
    const id=await activeDocument();
    const send=(method,args={})=>host.runtime.dispatch('document.'+method,{id,...args});
    const before=await send('status');
    const query={view:'text',textFormat:'structured',pageNumbers:pages};
    await assert.rejects(send('preview',{...query,textOrder:'none'}),/顺序/);
    const projection=async(textOrder,nativeTextOnly=false)=>(await send('preview',{...query,textOrder,nativeTextOnly})).content;
    await hit('conversion tools','.document-ribbon [role=tab][aria-label="转换"]');
    await hit('choose body text','.document-ribbon '+action('提取文字'));
    await valueOf(select('页码范围'),pages.join(','));
    await valueOf(select('页间分隔'),'form');
    const inspect=async(order,native=false)=>{
      await valueOf(select('文字顺序'),order);
      await valueOf(select('提取范围'),native?'native':'body');
      await until(()=>evaluate('!!'+ui(save)),'preview '+tag+' '+order+' '+native)
        .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui(popup+'[role=status]')+'?.innerText'))});
      const doc=await projection(order,native);
      assert.equal(doc.order,order);
      assert.deepEqual(doc.selected,pages);
      const body=await evaluate(ui(popup+'textarea')+'.value');
      const list=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(popup+'li')+'),li=>li.innerText)');
      assert.match(await evaluate(ui(popup+'[role=status]')+'.innerText'),/UTF-8.*保留.*空格.*换行/);
      assert.equal(body,doc.pages.map(p=>p.text).join('\f'));
      const spans=doc.pages.flatMap(p=>p.spans.map(t=>({page:p.page,...t})));
      assert.equal(list.length,spans.length);
      for(const [i,span] of spans.entries()){
        assert.ok(list[i].includes('第 '+span.page+' 页')&&list[i].includes(span.start+'–'+span.end));
        if(native)assert.equal(span.sourceType,'native');
      }
      return {body,list};
    };
    const drawing=await inspect('drawing');
    if(file===mixed){
      const native=await inspect('reading',true);
      assert.doesNotMatch(native.body,/HIDDEN OCR|EDITABLE OCR/);
      await shot('pdf-text-native-body');
    }
    const final=await inspect('reading');
    if(file===tagged){
      assert.equal(final.body.split('\f').length,4);
      assert.match(final.body,/读/);
      assert.notEqual(final.body,drawing.body);
    }
    if(file===mixed){
      assert.match(final.body,/HIDDEN OCR/);assert.match(final.body,/EDITABLE OCR/);
      assert.match(final.list.join(' '),/隐藏 OCR/);assert.match(final.list.join(' '),/可编辑 OCR/);
      assert.match(final.list.join(' '),/原生文字/);
    }
    if(file===column)assert.equal(final.body,'L1\nL2\nL3\nR1\nR2\nR3');
    await shot('pdf-text-'+tag);
    await hit('download UTF-8 with page separators',save);
    const name=file.replace('.pdf','-text.txt'),dest=join(project,name);
    await until(()=>existsSync(dest)&&readFileSync(dest).length>0,'save text');
    const raw=readFileSync(dest);
    assert.equal(new TextDecoder('utf-8',{fatal:true}).decode(raw),final.body);
    assert.deepEqual(raw,Buffer.from(final.body,'utf8'));
    assert.deepEqual(await send('status'),before);
    assert.deepEqual(readFileSync(join(project,file)),original);
    copyFileSync(dest,join(out,name));
    proof.push({file,source:hash(original),name,bytes:raw.length,drawing,final});
    writeFileSync(join(out,'text-output.json'),JSON.stringify(proof,null,2));
    await toggleMax(false);
    await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
    await hit('refresh text files','[role=menuitem][aria-label="刷新"]');
    await hit('reopen TXT from the file tree','.file-row[aria-label="'+name+'"]');
    await until(()=>evaluate('!!document.querySelector(".editor-pane .monaco-editor") && monaco.editor.getModels().some(m=>m.getValue()==='+JSON.stringify(final.body)+')'),'read saved text model');
    const {data}=await call('Page.captureScreenshot',{format:'png'});
    writeFileSync(join(out,'reopened-'+tag+'.png'),Buffer.from(data,'base64'));
  }
}
