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

const city='pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf';
const metrics='pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf';
export const pdfCoreMissingFixtures=[city];
export const pdfCoreGlyphRangesFixtures=[metrics];
const stage=n=>'.pdf-stage[data-page="'+n+'"]:not([hidden])';
const page=n=>stage(n)+' canvas.pdf-page';
const reader='.document-reading-controls:not([hidden])';
const mouse=(ctx,type,point,count=1)=>ctx.call('Input.dispatchMouseEvent',{type,...point,
  button:'left',buttons:type==='mousePressed'?1:0,clickCount:count});
async function doubleClick(ctx,point){
  for (const count of [1,2]) for(const type of ['mousePressed','mouseReleased'])await mouse(ctx,type,point,count);
}
async function owner({evaluate,rail,ui,until,selectChat,firstChat}){
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')'))await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'select the local PDF session');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
}
async function tool(ctx,name,input){
  let response=await ctx.host.runtime.dispatch('tool.invoke',{name,input,session:ctx.firstChat.id,workspace:ctx.workspace.id});
  if(response.detailResource)response=JSON.parse(ctx.host.runtime.resources.bytes(response.detailResource));
  if(!response.ok)throw new Error(response.text);
  return JSON.parse(response.text);
}
export async function checkPdfCoreMissingDesktop(ctx){
  const {openOffice,resize,activeDocument,hit,host,until,evaluate,ui,shot,call,project,savedChecklistSamples}=ctx;
  await resize(1460,980);
  await owner(ctx);
  const original=readFileSync(join(project,city));
  await openOffice(city,page(1));
  const id=await activeDocument();
  await hit('enter the native editor','button.document-mode[aria-label="编辑"]');
  await hit('show native text tools','[role=tab][aria-label="编辑"]');
  const status=()=>host.runtime.dispatch('document.status',{id});
  const read=async()=>(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:1,fontDiagnostics:true,glyphDetails:true}})).content;
  const first=await read(),before=await status();
  const item=first.items[0];
  assert.equal(item.text,'北京');
  assert.equal(item.fontDiagnostics.mapped,2);
  const at=await until(()=>evaluate(`(()=>{
    const span=${ui(stage(1)+' [data-pdf-inline-text-target]')};
    if(span?.textContent!=='北京')return;
    const r=span.getBoundingClientRect();
    return {x:r.left+r.width*.3,y:r.top+r.height*.5};
  })()`),'target the two embedded characters');
  await doubleClick(ctx,at);
  const input=stage(1)+' .pdf-inline-text-input',error=stage(1)+' .pdf-inline-text-error:not([hidden])';
  await until(()=>evaluate(ui(input)+'?.value==="北京"'),'edit the limited CID subset');
  await evaluate(ui(input)+'.select()');
  await call('Input.insertText',{text:'上海'});
  const message=await until(()=>evaluate(ui(error)+'?.textContent'),'report unavailable characters before committing');
  assert.match(message,/offset 0 .*U\+4E0A.*offset 1 .*U\+6D77/u);
  assert.match(message,/替代字体/u);
  assert.equal(await evaluate(ui(input)+'.value'),'上海');
  assert.deepEqual(await read(),first);
  assert.deepEqual(await status(),before);
  await shot('pdf-k086-unencodable-draft');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(input)),'dismiss only the uncommitted draft');
  assert.deepEqual(await status(),before);
  assert.deepEqual(await read(),first);
  await assert.rejects(tool(ctx,'document_edit',{id,revision:before.revision,edit:{
    operation:'replaceText',pageNumber:1,target:item.editTarget,text:'上海'}}),/U\+4E0A.*U\+6D77/);
  assert.deepEqual(await read(),first);
  assert.deepEqual(await status(),before);
  assert.deepEqual(readFileSync(join(project,city)),original);
  writeFileSync(join(savedChecklistSamples??project,'missing.json'),JSON.stringify({city,first,message,after:await status()}));
  console.log('PDF-K-086 missing glyph offsets, draft, cancel, font and AST verified');
}

export async function checkPdfCoreGlyphRangesDesktop(ctx){
  const {openOffice,resize,activeDocument,hit,host,until,evaluate,ui,shot,valueOf,project,savedChecklistSamples,
    saveDocument,reopenSavedOffice}=ctx;
  await resize(1760,1000);
  await owner(ctx);
  await openOffice(metrics,page(1));
  const where=stage(4);
  const records=[];
  async function inspect(label) {
    const id=await activeDocument();
    await valueOf(reader+' input[type=number]','4');
    await hit('fit the native metric page',reader+' button[aria-label="适应整页"]');
    await until(()=>evaluate('Boolean('+ui(page(4))+')&&'+ui(where+' .pdf-text')+'?.textContent.includes("SKEW AB")'),'see the metric witnesses');
    const result=await tool(ctx,'document_read',{id,pdf:{scope:'text',page:4,glyphDetails:true,order:'drawing'}});
    const rows=result.content.items;
    const record={label,tests:[]};
    for(const text of ['MIRROR AB','ROTATE','SKEW AB']){
      const row=rows.find(i=>i.text===text);
      for(const index of [0,row.glyphs.length-1]){
        const glyph=row.glyphs[index];
        const [u,v]=glyph.baseline.map((n,i)=>(n+glyph.endPoint[i])/2+.38*(glyph.emTop[i]-glyph.origin[i]));
        const at=await until(()=>evaluate(`(()=>{
          const canvas=${ui(page(4))},b=canvas?.getBoundingClientRect();
          if(!b?.width)return;
          const x=b.left+b.width*${u/1280},y=b.top+b.height*${1-v/420};
          const node=document.elementFromPoint(x,y);
          return {x,y,found:node?.closest('.pdf-text span')?.textContent};
        })()`),'project the Agent character position into the real editor');
        assert.equal(at.found,text,JSON.stringify({index,at,text,u,v}));
        await doubleClick(ctx,{x:at.x,y:at.y});
        const expected=index===0?text.split(' ')[0]:text.split(' ').at(-1);
        const selected=await until(()=>evaluate(`(()=>{
          const s=getSelection(),a=s?.anchorNode;
          if(!s||!a||a!==s.focusNode||s.toString().trim()!==${JSON.stringify(expected)})return;
          return {text:s.toString(),start:Math.min(s.anchorOffset,s.focusOffset),end:Math.max(s.anchorOffset,s.focusOffset)};
        })()`),'select '+expected+' from '+text+' glyph '+index).catch(async e=>{
          const state=await evaluate('({selected:getSelection()?.toString(),anchor:getSelection()?.anchorOffset,focus:getSelection()?.focusOffset})');
          throw new Error(e.message+' '+JSON.stringify({at,state}),{cause:e});
        });
        assert.ok(selected.start<=glyph.start && glyph.end<=selected.end);
        record.tests.push({text,index,at,selected,origin:glyph.origin});
      }
    }
    await shot('pdf-k066-'+label);
    records.push(record);
    return {id,result,rows};
  }
  const {id,rows}=await inspect('before');
  await hit('enter edit mode','button.document-mode[aria-label="编辑"]');
  const status=()=>host.runtime.dispatch('document.status',{id});
  await until(async()=>(await status()).mode==='edit','use the active AST editor');
  const run=(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:4,order:'drawing'}})).content.items[0];
  await tool(ctx,'document_edit',{id,revision:(await status()).revision,edit:{operation:'replaceText',pageNumber:4,
    target:run.editTarget,replacements:[{start:218,end:219,text:'T'}]}});
  await until(async()=>(await status()).dirty,'an actual committed change');
  const committed=(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:4,glyphDetails:true,order:'drawing'}})).content.items;
  const before=rows[0].glyphs.at(-1),after=committed[0].glyphs.at(-1);
  assert.equal(before.start,218);
  assert.equal(rows[0].text.slice(-3),'END');
  assert.equal(committed[0].text.slice(-3),'ENT');
  assert.equal(after.outlineBounds.length,4);
  assert.notDeepEqual(after.outlineBounds,before.outlineBounds);
  // D and T share this fixture's advance, but their painted shapes differ.
  const expected=rows.map(r=>r.glyphs.slice());
  expected[0][expected[0].length-1]={...before,outlineBounds:after.outlineBounds};
  assert.deepEqual(committed.map(r=>r.glyphs),expected);
  await saveDocument();
  await reopenSavedOffice(metrics,page(1));
  const reopened=await inspect('reopened');
  assert.equal(reopened.rows[0].text.slice(-3),'ENT');
  assert.deepEqual(reopened.rows.map(r=>r.glyphs),committed.map(r=>r.glyphs));
  assert.deepEqual(records[0].tests.map(t=>t.selected),records[1].tests.map(t=>t.selected));
  writeFileSync(join(savedChecklistSamples??project,'ranges.json'),JSON.stringify(records));
  console.log('PDF-K-066 first and last glyphs in reflected, rotated and skew text verified after reopening');
}

export {editReady,tool,stateOf,doubleClick,owner,stage,page,reader,action};
const clearance='pdf-core-mokrew-k099-text-clearance-20261214-ba49.pdf';
export const pdfCoreClearanceFixtures=[clearance];
const controls='.document-ribbon:not([hidden])';
const action=label=>'button[aria-label='+JSON.stringify(label)+']';
async function editReady(ctx,file,n){
  const {openOffice,activeDocument,hit,resize,valueOf,until,evaluate,ui}=ctx;
  await resize(1460,980);
  await owner(ctx);
  await openOffice(file,page(1));
  if(n>1)await valueOf(reader+' input[type=number]',String(n));
  await hit('fit the test page',reader+' '+action('适应整页'));
  await hit('enter editor','button.document-mode[aria-label="编辑"]');
  await hit('show native text tools',controls+' [role=tab][aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(stage(n)+' [data-office-pdf-text]')+')'),'show selectable text on page '+n);
  return activeDocument();
}
async function stateOf(ctx,n){
  const id=await ctx.activeDocument();
  const body=(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:n,order:'drawing',glyphDetails:true,fontDiagnostics:true}})).content;
  return body.items.map(r=>[r.text,r.x,r.y,r.width,r.fontSize,r.fontDiagnostics?.sha256,r.glyphs.map((g,i)=>
    [g.start,g.end,g.origin,g.nativeAdvance,r.sourceCodes?.[i]?.hex,r.sourceCodes?.[i]?.gid])]);
}
async function historyAndReopen(ctx,id,file,n,initial,changed,evidence){
  const {saveDocument,reopenSavedOffice,host,workspace,firstChat,project,savedChecklistSamples}=ctx;
  for(const direction of ['undo','redo']){
    await host.runtime.dispatch('document.command',{id,workspace:workspace.id,session:firstChat.id,direction});
    const result=await stateOf(ctx,n);
    assert.deepEqual(result,direction==='undo'?initial:changed);
  }
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  const reopened=await stateOf(ctx,n);
  assert.deepEqual(reopened,changed);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,file),readFileSync(join(project,file)));
  writeFileSync(join(savedChecklistSamples??project,'reopen.json'),JSON.stringify({file,initial,changed,reopened,evidence}));
}
export async function checkPdfCoreFallbackDesktop(ctx){
  const {hit,project,ui,evaluate,until,valueOf,shot}=ctx;
  const path=join(project,'MokrewLocalCjkTest.ttf');
  const bytes=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/pdf/font-87/MokrewLocalCjkTest-ee38813e.ttf'));
  assert.equal(createHash('sha256').update(bytes).digest('hex'),'ee38813ea00c3e32add4268fff7fff9e39417b4913cb13be2415164a47807cc2');
  writeFileSync(path,bytes,{flag:'wx'});
  const id=await editReady(ctx,city,2),initial=await stateOf(ctx,2);
  assert.equal(initial[0][0],'王明');
  const sel=stage(2)+' [data-office-pdf-text]';
  const picker='.path-picker[open]',dialog='.pdf-embedded-font[open]';
  await evaluate(`(()=>{
    const span=[...document.querySelectorAll(${JSON.stringify(sel)})].find(s=>s.textContent==='王明');
    const range=document.createRange();range.setStart(span.firstChild,0);range.setEnd(span.firstChild,2);
    getSelection().removeAllRanges();getSelection().addRange(range);
    const r=range.getBoundingClientRect();
    span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+4,clientY:r.top+r.height/2}));
  })()`);
  await hit('select local font',controls+' '+action('用替换字体编辑')+':not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-list[aria-busy=false]')+')'),'open font chooser');
  await evaluate(`(()=>{const form=${ui(picker+' .path-picker-toolbar')};
    form.querySelector('input').value=${JSON.stringify(path)};form.requestSubmit()})()`);
  await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-row[aria-selected=true][data-path='+JSON.stringify(path)+']')+')'),'pick the permitted CJK face');
  await hit('accept the local font',picker+' '+action('确认')+':not(:disabled)');
  await hit('keep original codes',dialog+' .pdf-only-missing');
  const input=dialog+' textarea',detail=dialog+' .pdf-replacement-font-width';
  const type=async text=>{
    await valueOf(input,text);
    await evaluate(ui(input)+'.dispatchEvent(new InputEvent("input",{bubbles:true}))');
  };
  const pending=async pattern=>until(()=>evaluate('('+pattern+'.test('+ui(detail)+'?.textContent))&&'+ui(detail)+'.textContent'),'measure '+pattern);
  await type('王𠀀');
  const unavailable=await pending(/U\+20000/);
  assert.equal(await evaluate(ui(input)+'.value'),'王𠀀');
  assert.equal(await evaluate(ui(dialog+' '+action('应用替换字体'))+'.disabled'),true);
  assert.deepEqual(await stateOf(ctx,2),initial);
  await shot('pdf-k087-unavailable');
  await type('王明龘');
  const denied=await pending(/超出原选区宽度/);
  assert.match(denied,/66 \/ 44 pt/);
  assert.deepEqual(await stateOf(ctx,2),initial);
  await hit('explicitly allow use of empty line end',dialog+' .pdf-extend-line');
  const allowed=await pending(/已核对行尾空间/);
  await shot('pdf-k087-measured');
  await hit('embed only 龘',dialog+' '+action('应用替换字体')+':not(:disabled)');
  await until(()=>evaluate('!'+ui(dialog)),'finish a single PDF edit');
  const changed=await stateOf(ctx,2);
  assert.deepEqual(changed[0],initial[0]);
  assert.deepEqual(changed[1].slice(0,5),['龘',79,364,22,22]);
  assert.equal(changed[1][6][0].at(-1),22550);
  await shot('pdf-k087-supplement');
  await historyAndReopen(ctx,id,city,2,initial,changed,{unavailable,denied,allowed});
  console.log('PDF-K-087 desktop retained the original subset and added only 龘');
}

export async function checkPdfCoreClearanceDesktop(ctx){
  const {ui,evaluate,until,shot,call}=ctx;
  const id=await editReady(ctx,clearance,1),initial=await stateOf(ctx,1);
  const selector=stage(1)+' [data-pdf-inline-text-target]';
  const at=await until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll(${JSON.stringify(selector)})].find(s=>s.textContent==='BB');
    if(!span)return;
    const r=span.getBoundingClientRect();return {x:r.left+r.width*.25,y:r.top+r.height*.48};
  })()`),'identify the text beside the narrow vector');
  await doubleClick(ctx,at);
  const input=stage(1)+' .pdf-inline-text-input',error=stage(1)+' .pdf-inline-text-error:not([hidden])';
  await until(()=>evaluate(ui(input)+'?.value==="BB"'),'enter BB');
  const type=async text=>{await evaluate(ui(input)+'.select()');await call('Input.insertText',{text})};
  await type('WWWWW');
  const message=await until(()=>evaluate(ui(error)+'?.textContent'),'show the first occupied glyph');
  assert.match(message,/4–5.*矢量图形/);
  assert.equal(await evaluate(ui(input)+'.value'),'WWWWW');
  assert.deepEqual(await stateOf(ctx,1),initial);
  await shot('pdf-k099-reject');
  await type('WWWW');
  await until(()=>evaluate('!'+ui(error)),'clear the conflict for four characters');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',
    {type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:process.platform==='darwin'?4:2});
  await until(()=>evaluate('!'+ui(input)),'accept the fitting text');
  const changed=await stateOf(ctx,1),index=initial.findIndex(row=>row[0]==='BB');
  assert.deepEqual(changed[index].slice(0,5),['WWWW',40,650,48,20]);
  for(const [i,row] of initial.entries())if(i!==index)assert.deepEqual(changed[i],row);
  await shot('pdf-k099-accepted');
  await historyAndReopen(ctx,id,clearance,1,initial,changed,{message});
  console.log('PDF-K-099 first collision, retained draft and safe resubmission verified');
}
