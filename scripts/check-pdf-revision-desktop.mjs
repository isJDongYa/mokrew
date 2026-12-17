import assert from 'node:assert/strict';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
const field=process.env.MOKREW_PDF_REVISION;
const text=field==='rotate',check=field==='Approved';
export const samples=[text?'arch07-input-2319972b44bc.pdf':'arch07-input-ba7b2d2b1be5.pdf'];
export async function verifyRevision(ctx){
  const {firstChat,selectChat,rail,ui,hit,until,evaluate,mouseClick,call,shot}=ctx;
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')'))await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'select chat for scoped tool calls');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  const page='.pdf-stage[data-page="1"]:not([hidden])';
  const control=page+' .pdf-page-widget [aria-label="'+field+'"]';
  const ribbon='.document-ribbon:not([hidden])';
  const initial=text?'ROTATED 27':check?'Off':'417',changed=text?'ROTATED 327':check?'Yes':'842';
  async function key(key,windowsVirtualKeyCode){
    const event={key,code:key,windowsVirtualKeyCode};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...event,...(key==='Enter'?{text:'\r',unmodifiedText:'\r'}:{})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...event});
  }
  let inspected=false;
  await checkSessionDesktop(ctx,{
    name:samples[0],surface:page+' canvas.pdf-page',initial,changed,scope:{session:firstChat.id},
    async show(value){
      if(text)await until(()=>evaluate('[...document.querySelectorAll('+JSON.stringify(page+' .pdf-text span')+')]'
        +'.some(run=>run.textContent==='+JSON.stringify(value)+')'),'visible text '+value);
      else {
        // Widget controls mount when the user enters Fill. Inspect the original
        // page without toggling edit mode before the shared desktop driver.
        if(!inspected){
          inspected=true;
          await until(()=>evaluate(ui(page+' canvas.pdf-page')+'?.width>0'),'source page');
          return;
        }
        if((await ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument(),session:firstChat.id})).mode!=='edit')
          await hit('edit the reopened copy','button.document-mode[aria-label="编辑"]');
        if(!await evaluate(ui(control)+'?.getClientRects().length>0')){
          await hit('form tools',ribbon+' [role=tab][aria-label="填写并签名"]');
          await hit('enable form fields',ribbon+' button[aria-label="填写字段"]:enabled');
        }
        await until(()=>evaluate(`(()=>{const f=${ui(control)};return f&&f.getClientRects().length>0&&
        (f.type==='checkbox'?(f.checked?'Yes':'Off'):f.value)===${JSON.stringify(value)}})()`),'visible field '+field+' '+value).catch(async error=>{
          await shot('field-refresh-failure');
          const dom=await evaluate(`[...document.querySelectorAll('.pdf-page-widget input')].map(e=>[e.getAttribute("aria-label"),e.value,e.checked,e.disabled,e.getClientRects().length,e.closest('[data-pdf-revision]')?.dataset.pdfRevision])`);
          const id=await ctx.activeDocument();
          const status=await ctx.host.runtime.dispatch('document.status',{id,session:firstChat.id});
          const native=ctx.host.runtime.tree.startById('mokrew.document.pdf').get(id).native;
          const state=(await ctx.host.runtime.dispatch('document.preview',{id,session:firstChat.id,page:1})).content;const focus=await evaluate('document.activeElement?.outerHTML.slice(0,250)');
          console.log('diagnostics',JSON.stringify({dom,focus,stage:status.mode,version:status.revision,root:native.ast().revision,
            fields:state.formFields?.map(v=>[v.name,v.value]),display:state.astRevision}));
          throw error;
        });
      }
    },
    async query(read){
      const reply=await read({pdf:text?{scope:'text',page:1,lastPage:1}:{scope:'fields'}});
      const records=reply.content.items;
      const target=records.find(r=>text?r.text.startsWith('ROTATED '):r.name===field);
      assert.ok(target);
      if(text){
        assert.equal(target.fontSize,17);
        assert.deepEqual(target.style.color,[1,1,1]);
        assert.equal(records[0].text,'ALPHA 417');
        assert.ok(Math.abs(Math.atan2(target.transform[1],target.transform[0])*180/Math.PI-27)<0.001);
      }else{
        const amount=records.find(r=>r.name==='Amount');
        assert.equal(amount.defaultValue,'417');
        assert.equal(check?amount.value:records.find(r=>r.name==='Approved').value,check?'417':'Off');
      }
      return {reply,target,value:text?target.text:target.value};
    },
    async manual(){
      if(text){
        await hit('edit native text',ribbon+' [role=tab][aria-label="编辑"]');
        await until(()=>evaluate(`(()=>{
          const span=[...document.querySelectorAll(${JSON.stringify(page+' [data-pdf-inline-text-target]')})].find(v=>v.textContent===${JSON.stringify(initial)});
          if(!span)return false;span.scrollIntoView({block:'center'});span.focus();return document.activeElement===span;
        })()`),'focus rotated run');
        await key('F2',113);
        const editor=ui(page+' .pdf-inline-text-input');
        await until(()=>evaluate('document.activeElement==='+editor),'inline text');
        await evaluate(editor+'.setSelectionRange(8,8)');
        await call('Input.insertText',{text:'3'});
        assert.equal(await evaluate(editor+'.value'),changed);
        await shot('native-rotated-draft');
        await key('Enter',13);
      }else{
        await mouseClick(control);
        if(!check){
          await until(()=>evaluate('document.activeElement==='+ui(control)),'field focus');
          await evaluate(ui(control)+'.select()');
          await call('Input.insertText',{text:changed});
          await shot('amount-before-tab');
          await key('Tab',9);
        }
      }
    },
    agent:({target})=>text?{kind:'pdf.replaceText',pageNumber:1,target:target.editTarget,text:changed}:
      {kind:'pdf.setFormFieldValue',fieldName:field,value:changed,objectHandle:target.handle},
    compare:(a,b)=>{
      assert.equal(a.value,b.value);
      if(text)assert.deepEqual(a.target.transform,b.target.transform);
      else assert.deepEqual(a.target.widgets[0].rect,b.target.widgets[0].rect);
    },
  });
}
