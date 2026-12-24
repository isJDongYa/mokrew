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
import {join} from 'node:path';
import { installed } from './document-check.mjs';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {exercisePdfEdit,resolvePdfFixture} from './pdf-edit-cycle.mjs';
import {cases as media} from './pdf-media-cases.mjs';
import {cases as attachments} from './pdf-attachment-cases.mjs';
import {cases as structure} from './pdf-structure-cases.mjs';
import {cases as navigation} from './pdf-navigation-cases.mjs';
import {cases as actions} from './pdf-field-action-cases.mjs';
import {cases as graphics} from './pdf-graphic-cases.mjs';
import {cases as annotations} from './pdf-review-cases.mjs';

const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf');
const corpus=readdirSync(source);
const fixture=id=>resolvePdfFixture(corpus,id);
const cases=[...navigation,...annotations,...graphics,...actions,...structure,...attachments,...media];
const requested=new Set(process.env.MOKREW_PDF_COMMAND_CASE?.split(',')??cases.map(item=>item.id));
const selected=cases.filter(item=>requested.has(item.id));
assert.deepEqual(new Set(selected.map(item=>item.id)),requested,'select known PDF edit cases');
assert.ok(selected.length,'select one or more PDF edit cases');
const copyName=spec=>spec.id+'.pdf';
export const editFixtures=selected.map(spec=>[fixture(spec.file),copyName(spec)]);

export async function checkEditCycle(ctx) {
  const {host,workspace,firstChat,activeDocument,openOffice,reopenSavedOffice,shot,resize,saveDocument,
    project,savedChecklistSamples:out,evaluate,until,ui,hit,toggleMax}=ctx;
  const {parsePdfDocumentAst:parse}=await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentAst.js');
  const sample=name=>readFileSync(join(source,name));
  const save=(name,value)=>writeFileSync(join(out,name+'.json'),JSON.stringify(value,null,2));
  const send=(method,args)=>host.runtime.dispatch(method,{workspace:workspace.id,...args});
  const query=async(id,scope,params)=>{
    let response=await send('tool.invoke',{name:'document_read',session:firstChat.id,input:{id,pdf:{scope,...params}}});
    if(response.detailResource) response=JSON.parse(host.runtime.resources.bytes(response.detailResource));
    assert.ok(response.ok,response.text);
    return JSON.parse(response.text).content;
  };
  const canvas='canvas.pdf-page';
  await resize(1460,980);
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('!!'+ui(chat))) await ctx.rail('sessions');
  await until(()=>evaluate('!!'+ui(chat)),'select the isolated Agent session');
  await ctx.selectChat(firstChat.id);
  if(!await evaluate('!!'+ui('.file-list'))) await ctx.rail('files');
  for(const [index,spec] of selected.entries()){
    if(index) await toggleMax(false);
    const name=copyName(spec);
    const env={send,query,
      async edit(){
        if(!await evaluate('!!'+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')))
          await hit('edit the file-tree copy','button.document-mode[aria-label="编辑"]');
        await until(()=>evaluate('!!'+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')),'enter edit mode');
      },
      async open(){
        await openOffice(name,canvas);
        await env.edit();
        return {id:await activeDocument(),path:join(project,name)};
      },
      async observe(stage) {
        await until(()=>evaluate('!!'+ui(canvas)+'?.width'),'paint the active PDF');
        await shot('pdf-'+spec.id+'-'+stage);
      },
      async publish() {
        await saveDocument();
        await reopenSavedOffice(name,canvas);
        return activeDocument();
      }};
    await exercisePdfEdit(env,spec,{fixture,sample,out,parse,save});
    if(spec.id==='KM4-026'||spec.id==='KM1-031'){
      const id=await activeDocument();
      if((await send('document.status',{id})).mode==='edit')
        await hit('read the saved destination','button.document-mode[aria-label="只读"]');
      if(spec.id==='KM1-031'){
        await hit('display the updated outline','.document-reading-controls button[aria-label="书签导航"]');
        const row=title=>'.office-nav:not([hidden]) .pdf-bookmark-row[aria-label="'+title+'"]';
        await until(()=>evaluate('!!'+ui(row('Root'))),'render the original root row');
        if(!await evaluate(ui(row('Root'))+'?.getAttribute("aria-expanded")==="true"')){
          await evaluate(ui(row('Root'))+'.focus()');
          for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',
            {type,key:'ArrowRight',code:'ArrowRight',windowsVirtualKeyCode:39});
        }
        await hit('follow the updated bookmark',row('Updated'));
      } else {
        await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="160%"'),'honor the opening zoom');
      }
      await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("3 /")'),'arrive at the saved page 3 target');
      await shot('pdf-'+spec.id+'-landing-page');
      assert.equal((await send('document.status',{id})).dirty,false);
    }
    console.log('Verified',spec.id,fixture(spec.file),name);
  }
}
