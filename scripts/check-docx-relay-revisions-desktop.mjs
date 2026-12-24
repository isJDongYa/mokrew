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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {relayFiles,left,control,anchor,original,comments,checkSpan} from './check-docx-relay-revisions.mjs';
export {relayFiles};
export async function checkRelayDesktop(ctx){
  const {call,openOffice,activeDocument,host,shot,resize,ui,evaluate,until,hit,project,tree,
    savedChecklistSamples,reopenSavedOffice,saveDocument}=ctx;
  const {clickGlyph,cursor,status,history}=localDocxDriver(ctx);
  const name=relayFiles[0],file=join(project,name);
  const surface='.document-body .office-page[data-document-page]';
  const line=id=>surface+' p[data-paragraph="'+id+'"]';
  const hash=data=>createHash('sha256').update(data).digest('hex');
  const report={name,build:hash(readFileSync(join(tree,'tree-lock.json'))),original:hash(readFileSync(file)),steps:[]};
  const record=(label,fields)=>{
    report.steps.push({label,...fields});
    writeFileSync(join(savedChecklistSamples,'relay.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Relay',label,fields.right??'',fields.cursor??'');
  };
  async function read(word){
    const st=await status();
    const workspace=ctx.workspace?.id??st.workspaceId;
    let result=await host.runtime.dispatch('tool.invoke',{workspace,name:'document_read',input:{id:await activeDocument(),word}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return (result.value??JSON.parse(result.text)).content.word;
  }
  const show=async (label,right)=>{
    const s=await status();
    const mark=(await read({scope:'bookmarks'})).items.find(v=>v.name===anchor);
    checkSpan(mark,right,25,73);
    const details=[];
    for(const [id,a,b]of comments){
      const comment=(await read({scope:'comments',id})).comment;
      checkSpan(comment,right,a,b);
      assert.equal(comment.referenceParagraphId,right||left);
      assert.equal(comment.referenceOffset,right?b-30:b);
      details.push({id,reference:comment.referenceParagraphId,offset:comment.referenceOffset,durable:comment.durableId});
    }
    const text=async id=>(await read({scope:'paragraph',id})).text;
    const parts=[await text(left),right?await text(right):'',await text(control)];
    assert.deepEqual(parts,right?[original.slice(0,30),original.slice(30),original]:[original,'',original]);
    const body=await until(async()=>{
      const state=await evaluate(`[${JSON.stringify(left)},${JSON.stringify(right)},${JSON.stringify(control)}].map(id=>!id?'':Array.from(document.querySelectorAll('p[data-paragraph="'+id+'"]'),p=>p.textContent).join(''))`);
      return state[0]?.includes(parts[0])&&state[1]?.includes(parts[1])&&state[2]?.includes(parts[2])&&state;
    },'visible text of '+label);
    assert.equal((await status()).revision,s.revision);
    record(label,{right,cursor:s.cursor,revision:s.revision,details,mark,parts,body});
    await shot('relay-'+label);
  };
  const key=async(key,code)=>{
    const event={key,code:key,windowsVirtualKeyCode:code};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...event,...(code===13?{text:'\r',unmodifiedText:'\r'}:{})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...event});
  };
  const edit=async()=>{
    if((await status()).mode!=='edit')await hit('start editing','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(line(left))+')'),'find the marked paragraph');
  };
  const focus=async(id,offset)=>{
    await clickGlyph(line(id),offset);
    await until(async()=>{const c=await cursor();return c?.id===id&&c.offset===offset},'paper caret at '+offset);
  };
  await resize(1660,1000);await openOffice(name,surface);await edit();
  await show('start',null);
  await focus(left,30);
  const s=await status();
  await key('Enter',13);
  const right=await until(async()=>{
    const c=await cursor();return (await status()).cursor===s.cursor+1&&c&&c.offset===0&&c.id!==left&&c.id!==control&&c.id;
  },'new paragraph and caret');
  const stage=async(label,after,before)=>{
    await show(label,after);await history('撤销');await show(label+'-undo',before);
    await history('重做');await show(label+'-redo',after);
    const prior=await activeDocument();
    await saveDocument();
    const bytes=readFileSync(file);
    writeFileSync(join(savedChecklistSamples,label+'.docx'),bytes);
    await reopenSavedOffice(name,surface);
    assert.notEqual(await activeDocument(),prior);
    await edit();await show(label+'-reopened',after);
    record(label+'-saved',{sha:hash(bytes)});
  };
  await stage('split',right,null);
  await focus(right,0);await key('Backspace',8);
  await until(async()=>{const c=await cursor();return c?.id===left&&c.offset===30},'caret follows the join');
  await stage('merged',null,right);
}
