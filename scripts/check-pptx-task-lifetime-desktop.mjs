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
import {peer,selectSharedFiles} from './check-document-peer.mjs';
import assert from 'node:assert/strict';
import {createHash,randomUUID} from 'node:crypto';
import {existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const file='arch07-input-b0d15b5a6861.pptx';
export const taskLifetimeFixtures=[file];
const sha=b=>createHash('sha256').update(b).digest('hex');
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';

// Pause the real provider between rendering and publication. The view may
// disappear, button up the same file again or cancel before the sink resumes.
export async function checkTaskLifetime(ctx) {
  const {openOffice,host,activeDocument,workspace:{id:workspace},until,hit,shot,tree,
    savedChecklistSamples:out,project,evaluate,ui}=ctx;
  const path=join(project,file);
  const source=sha(readFileSync(path));
  const report={file,source,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),runs:[]};
  const runtime=host.runtime;
  const engine=runtime.tree.startById('mokrew.document.pptx');
  const docs=runtime.tree.startById('mokrew.documents');
  const tab='.tab button.title[title='+JSON.stringify(path)+']';
  const op=(name,args,signal)=>runtime.dispatch('document.'+name,{workspace,...args},signal);
  const save=()=>writeFileSync(join(out,'lifetime.json'),JSON.stringify(report,null,2));
  await selectSharedFiles(ctx,ctx);
  async function exercise(mode,view){
    await openOffice(file,page);
    const id=await activeDocument();
    const {revision}=await op('status',{id});
    const instance=engine.get(id).native;
    const {snapshot}=instance.preview({view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
    const second=randomUUID();
    if(view){
      await until(()=>view.evaluate('Boolean('+ui('#activity [data-rail-view="files"]')+' && document.body.innerText.includes("Desktop fixture session"))'),'second real editor');
      await selectSharedFiles(ctx,view);
      const item=ui('.file-row[aria-label="'+file+'"]');
      await until(()=>view.evaluate('!!'+item),'other file tree');
      await view.evaluate(item+'.click()');
      await until(()=>view.evaluate(ui('.tab[data-active=true]')+'?.dataset.documentId==='+JSON.stringify(id)+'&&!!'+ui(page)),'second editor tab');
    }else{
      const other=await op('open',{path,editor:true,pptxEditorClient:second});
      assert.equal(other.id,id);
      assert.equal(other.revision,revision);
    }
    const run={mode,id,snapshot,revision,steps:[],peer:view?.pid};
    report.runs.push(run);
    const observe=label=>{
      const retained=instance.retainedState();
      const live=Boolean(instance.ast());
      const item={label,live,retained,active:instance.activeExports(),mapped:docs.engines.has(id)};
      run.steps.push(item);save();
      return item;
    };
    const pending=Promise.withResolvers(),gate=Promise.withResolvers();
    const abort=new AbortController();
    const project=engine.driver.projection;
    const release=docs.presentationEditors.detach;
    let detached=0;
    docs.presentationEditors.detach=function(...args){
      if(args[0]===id)detached++;
      return release.apply(this,args);
    };
    const target=join(ctx.project,mode+'.png');
    const request={id,revision,path:target,copy:'pptx-output',slideId:'256',snapshot};
    let rendered;
    engine.driver.projection=async function(...args){
      const image=await project.apply(this,args);
      if(args[1].view==='presentation-print-page'){
        rendered=Buffer.from(image.base64,'base64');
        assert.equal(sha(rendered),image.sha256);
        run.rendered=image.sha256;
        pending.resolve();
        await gate.promise;
        if(mode==='failure')throw new Error('Interrupted page output');
      }
      return image;
    };
    try{
      const output=op('save',request,abort.signal);
      await Promise.race([pending.promise,output.then(()=>assert.fail('expected the native renderer'))]);
      assert.ok(observe('accepted').live);
      await ctx.toggleMax(false);
      await hit('close the file-tree tab during the pending export',tab+' ~ .tab-close');
      await until(()=>evaluate('!'+ui(tab)),'active tab closed');
      await until(()=>detached===1,'release the first editor client');
      assert.ok(observe('closed-first').live);
      assert.equal(engine.get(id).native,instance);
      await shot('output-in-flight-'+mode);
      if(view){
        await view.shoot('export-after-first-close');
        await view.evaluate(ui(tab+' ~ .tab-close')+'.click()');
        await until(()=>view.evaluate('!'+ui(tab)),'close the other editor');
        await until(()=>detached===2,'second editor released');
      }else assert.deepEqual(await op('releasePptxEditor',{id,revision,client:second}),{released:false});
      assert.equal(detached,2);
      assert.ok(observe('closed-last').live);
      assert.equal(engine.get(id).native,instance);
      const replacement=randomUUID();
      if(mode==='reattach'){
        const reopened=await op('open',{path,editor:true,pptxEditorClient:replacement});
        assert.equal(reopened.id,id);
      }
      if(mode==='cancel')abort.abort();
      gate.resolve();
      if (mode==='cancel'||mode==='failure'){
        await assert.rejects(output,error=>{
          run.error=error.message;
          return mode==='failure'?error.message.includes('Interrupted page output'):error.name==='AbortError'||/abort|取消/iu.test(error.message);
        });
        assert.ok(!existsSync(target));
      }else{
        const receipt=await output;
        const saved=readFileSync(receipt.path);
        assert.equal(sha(saved),sha(rendered));
        assert.equal(receipt.version,sha(saved));
        writeFileSync(join(out,mode+'.png'),saved);
        run.output=receipt.version;
      }
      if(mode==='reattach'){
        assert.equal(engine.get(id).native,instance);
        assert.ok(observe('reopened').live);
        assert.deepEqual(await op('releasePptxEditor',{id,revision,client:replacement}),{released:true});
      }
      const final=observe('settled');
      assert.equal(final.live,false);
      assert.equal(final.mapped,false);
      assert.equal(final.active,0);
      assert.ok(Object.values(final.retained).every(v=>v===0));
      assert.throws(()=>engine.get(id),/文档未打开/u);
      assert.equal(sha(readFileSync(path)),source);
    } finally {
      gate.resolve();
      engine.driver.projection=project;
      docs.presentationEditors.detach=release;
      save();
    }
  }
  await peer(ctx,view=>exercise('complete',view));
  for(const mode of ['cancel','failure','reattach'])await exercise(mode);
}
