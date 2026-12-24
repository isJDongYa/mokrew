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
import { downloadedZip as download } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {pathToFileURL} from 'node:url';

const name='arch07-input-b0d15b5a6861.pptx';
export const fitCopyFixtures=[name];
const sha=b=>createHash('sha256').update(b).digest('hex');
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const address={slideId:'256',shapeId:'3'};
function replace(n,fontFamily='Courier New'){
  const text='1234567890'.repeat(n).slice(0,n);
  return {kind:'presentation.setShapeText',...address,paragraphs:[{runs:[{text,fontSize:24,fontFamily}]}]};
}

export async function checkFixedTextCopy(ctx){
  const {call,openOffice,reopenSavedOffice,saveDocument,host,activeDocument,workspace,until,hit,shot,tree,
    savedChecklistSamples:out,project,ui,evaluate,resize}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,name), bytes=readFileSync(path), root=join(out,'download');
  const report={name,source:sha(bytes),build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),rejected:[]};
  mkdirSync(root,{recursive:true});
  const plan={view:'presentation-delivery-plan',selection:['fixedText']};
  const test=open(path,bytes);
  try {
    const initial=test.ast();
    const proposal=test.preview(plan);
    assert.equal(test.ast(),initial);
    test.apply(replace(41));
    const live=test.ast();
    const exportCopy={...plan,view:'presentation-export-copy',confirmation:proposal.confirmation};
    const mustFail=(fn,reason)=>{
      const ast=test.ast(),before=test.state();
      assert.throws(fn,e=>{report.rejected.push(e.message);return reason.test(e.message)});
      assert.equal(test.ast(),ast);assert.deepEqual(test.state(),before);
    };
    mustFail(()=>test.preview(exportCopy),/变化/u);
    mustFail(()=>test.preview({...exportCopy,confirmation:undefined}),/变化/u);
    assert.equal(test.ast(),live);
    test.apply(replace(41,'Unavailable fit face 417'));
    const missing=test.preview(plan);
    assert.ok(missing.blockers.length);
    mustFail(()=>test.preview({...exportCopy,confirmation:missing.confirmation}),/固定/u);
  }finally{test.close()}
  await resize(1650,1020);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:root});
  try{
    await openOffice(name,page);
    await hit('enter edit mode','button.document-mode[aria-label="编辑"]');
    const id=await activeDocument();
    const status=()=>host.runtime.dispatch('document.status',{id});
    await until(async()=>(await status()).mode==='edit','ready for editing');
    const old=await status();
    const result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_edit',
      input:{id,revision:old.revision,requestId:'long-title',command:replace(41)}});
    assert.equal(result.ok,true,result.text);
    const cursor=async(value)=>until(async()=>(await status()).cursor===value,'current history');
    await cursor(old.cursor+1);
    const changed=ui(page+' [data-slide-shape="3"] > .slide-text-box');
    const title=replace(41).paragraphs[0].runs[0].text;
    await until(()=>evaluate(changed+'?.textContent==='+JSON.stringify(title)),'current revision on the active slide');
    const before=await status();
    const session=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
    const ast=session.ast();
    const unchanged=async()=>{
      const current=await status();
      assert.equal(current.historyNode,before.historyNode);
      assert.equal(current.revision,before.revision);
      assert.equal(current.dirty,true);
      assert.equal(session.ast(),ast);
      assert.equal(sha(readFileSync(path)),report.source);
    };
    const modal='dialog.office-dependency-bundle[open]';
    const submit=modal+' button[aria-label="下载清理后的副本"]';
    const preview=async()=>{
      await hit('file menu','.document-ribbon:not([hidden]) .office-file-menu');
      await hit('prepare copy','[role=menuitem][aria-label="清理交付副本"]');
      await until(()=>evaluate(ui(submit)+'?.disabled===true'),'no implicit export');
      assert.equal(await evaluate(ui(modal+' input[name=fixedText]')+'.checked'),false);
      await hit('explicitly fix automatic sizes',modal+' input[name=fixedText]');
      await until(()=>evaluate(ui(submit)+'?.disabled===false'),'verified loss scope').catch(async error=>{
        console.error(await evaluate(ui(modal)+'?.innerText'));
        await shot('copy-scope-error');
        throw error;
      });
      const text=await evaluate(ui(modal)+'.innerText');
      console.log(text.slice(-237));
      assert.ok(text.includes('P1 / 3 →') && text.includes('P1 / 9 →') && text.includes('P1 / 11 →'));
      assert.ok(text.includes('不再自动缩字'));
      await unchanged();
      return text;
    };
    report.message=await preview();
    await shot('fixed-size-review');
    await hit('cancel export',modal+' header button');
    await until(()=>evaluate('!'+ui(modal)),'dismiss plan');
    await unchanged();
    assert.deepEqual(readdirSync(root),[]);
    assert.equal(await preview(),report.message);
    await hit('export only the confirmed copy',submit);
    const target=join(root,name.replace('.pptx','-交付副本.pptx'));
    const delivered=await until(()=>download(target),'finish downloading the delivery copy');
    await unchanged();
    report.copy=sha(delivered);
    const inspect=async (label,data,fixed)=>{
      const cold=open(label+'.pptx',data);
      try{
        const shape=cold.ast().presentation.slides[0].elements.find(s=>s.id==='3');
        const body=shape.textBody;
        const layout=cold.preview({view:'pptx-agent-ast',selector:{scope:'layout',page:1,shapeId:'3',detail:true}}).pptx.boxes.items[0];
        const file=strFromU8(unzipSync(data)['ppt/slides/slide1.xml']).split('name="Shrink"')[1].split('</p:sp>')[0];
        const font=body.paragraphs[0].runs[0].fontSize;
        const invalid=(await cold.validateSchema({})).invalidParts;
        assert.equal(invalid,0);
        assert.equal(shape.text,replace(41).paragraphs[0].runs[0].text);
        assert.equal(body.properties.overflow,fixed?'none':'text-autofit');
        assert.ok(fixed ? font<24 && layout.scale===1 : font===24 && layout.scale<1);
        assert.ok(file.includes(fixed?'a:noAutofit':'a:normAutofit'));
        assert.equal(layout.clippedRanges.length,0);
        return {font,mode:body.properties.overflow,scale:layout.scale,lines:layout.lines.map(l=>l.end),invalid};
      }finally{cold.close()}
    };
    report.converted=await inspect('copy',delivered,true);
    for (const [label,n] of [['撤销',0],['重做',1]]){
      await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
      await cursor(old.cursor+n);
    }
    await saveDocument();
    const ordinary=readFileSync(path);
    report.saved=sha(ordinary);
    assert.notEqual(report.copy,report.saved);
    report.original=await inspect('normal',ordinary,false);
    assert.deepEqual(report.converted.lines,report.original.lines);
    writeFileSync(join(out,'normal.pptx'),ordinary);
    writeFileSync(join(out,'fixed.pptx'),delivered);
    await reopenSavedOffice(name,page);
    const cold=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{...address,scope:'text',detail:true}});
    assert.equal(cold.content.pptx.paragraphs.items[0].text,replace(41).paragraphs[0].runs[0].text);
    assert.equal(sha(readFileSync(target)),report.copy);
    writeFileSync(join(out,'comparison.json'),JSON.stringify(report,null,2));
  }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
}
