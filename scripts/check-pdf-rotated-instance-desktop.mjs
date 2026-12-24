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
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {numberedFormFixture} from './pdf-form-text-fixture.mjs';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
export const rotatedInstances=[numberedFormFixture(true,true).name];
const initial='ROTATED 27',changed='ROTATED 28';
const paper='.pdf-stage[data-page="1"]:not([hidden])';
const surface=paper+' canvas.pdf-page';
const radians=n=>Math.PI*n/180;
function turn([x,y],angle){
  return [x*Math.cos(angle)-y*Math.sin(angle),x*Math.sin(angle)+y*Math.cos(angle)];
}
const near=(x,y)=>assert.ok(Math.abs(x-y)<.001,JSON.stringify([x,y]));
function verifyBaseline(target){
  const origin=turn([16,14],radians(12));
  const base=[264+10+origin[0],158+2+origin[1]];
  const advance=target.glyphs.slice(0,9).reduce((s,g)=>s+g.nativeAdvance,0);
  const offset=turn([advance,0],radians(27));
  const user=base.map((x,i)=>x+offset[i]);
  const expected=[(user[1]-20)*1.25,(460-user[0])*1.25];
  const glyph=target.glyphs[9];
  expected.forEach((n,i)=>near(n,glyph.baseline[i]));
  assert.deepEqual([glyph.start,glyph.end],[9,10]);
  return {base,user,expected,advance,glyph};
}
export async function checkRotatedInstance(ctx){
  const {firstChat,selectChat,rail,ui,hit,until,evaluate,call,shot,savedChecklistSamples:folder}=ctx;
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')'))await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'chat scope');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  const key=async(key,windowsVirtualKeyCode)=>{
    const event={key,code:key,windowsVirtualKeyCode};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...event,...(key==='Enter'?{text:'\r',unmodifiedText:'\r'}:{})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...event});
  };
  await checkSessionDesktop(ctx,{
    name:rotatedInstances[0],surface,initial,changed,scope:{session:firstChat.id},
    async show(value){
      await until(()=>evaluate(`(()=>{
        const items=[...document.querySelectorAll(${JSON.stringify(paper+' .pdf-text span')})]
          .filter(e=>e.textContent.startsWith('ROTATED ')).sort((a,b)=>a.getBoundingClientRect().top-b.getBoundingClientRect().top);
        return items.length===2&&items[0].textContent==='ROTATED 27'&&items[1].textContent===${JSON.stringify(value)};
      })()`),'independent rotated text calls '+value);
    },
    async query(read){
      const reply=await read({pdf:{scope:'text',page:1,lastPage:2,glyphDetails:true}});
      const [left,target,,second]=reply.content.items;
      assert.deepEqual([left.text,second.text],[initial,initial]);
      assert.ok(left.y>target.y);
      const geometry=verifyBaseline(target);
      if(reply.document?.source==='session'){
        const calls=row=>row.editTarget.formText.calls.map(c=>[c.streamObjectNumber,c.operatorIndex]);
        assert.deepEqual(calls(left),[[7,7],[10,2]]);
        assert.deepEqual(calls(second),[[8,7],[10,2]]);
        assert.deepEqual(calls(target)[0],[7,11]);
        assert.equal(calls(target)[1][1],2);
        if(target.text===initial)assert.equal(left.editTarget.formText.leaf.streamObjectNumber,target.editTarget.formText.leaf.streamObjectNumber);
      }else assert.equal(target.editTarget,undefined);
      return {reply,target,value:target.text,geometry};
    },
    async manual({geometry}){
      await hit('fit page','button[aria-label="适应整页"]');
      await hit('edit page text','.document-ribbon:not([hidden]) [role=tab][aria-label="编辑"]');
      const {glyph,base,advance}=geometry;
      const ink=await until(()=>evaluate(`(()=>{
        const canvas=${ui(surface)};
        if(!canvas || !canvas.width || document.querySelectorAll(${JSON.stringify(paper+' [data-pdf-inline-text-target]')}).length<2)return;
        const rect=canvas.getBoundingClientRect(),context=canvas.getContext('2d');
        const {baseline:b,endPoint:e,emTop:t}=${JSON.stringify(glyph)};
        for(const f of [.6,.52,.65,.4,.55,.45,.35,.7])for(const h of [.61,.64,.63,.56,.5,.44,.38]){
          const p=b.map((v,i)=>v+f*(e[i]-v)+h*(t[i]-v));
          const x=p[0]/325,y=1-p[1]/550;
          const rgb=Array.from(context.getImageData(Math.floor(x*canvas.width),Math.floor(y*canvas.height),1,1).data);
          if(rgb.slice(0,3).every(v=>v>210))return {f,h,rgb,p,rect:rect.toJSON(),screen:{x:rect.left+x*rect.width,y:rect.top+y*rect.height}};
        }
      })()`),'real painted white pixel inside the last glyph');
      const {rect,screen}=ink;
      const local=[(screen.x-rect.left)*325/rect.width,(rect.bottom-screen.y)*550/rect.height];
      const user=[460-local[1]/1.25,20+local[0]/1.25];
      const text=turn(user.map((v,i)=>v-base[i]),radians(-27));
      near(text[0],advance+ink.f*glyph.nativeAdvance);
      near(text[1],ink.h*17);
      writeFileSync(join(folder,'point.json'),JSON.stringify({geometry,ink,user,text,local},null,2));
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...screen,button:'left',buttons:1,clickCount:1});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...screen,button:'left',clickCount:1});
      await until(()=>evaluate(`(()=>{
        const node=document.activeElement;
        return node?.textContent==='ROTATED 27' && node.hasAttribute('data-pdf-inline-text-target')
          && node.getBoundingClientRect().top>${rect.top+rect.height*.5};
      })()`),'the pointer chose the lower call');
      await shot('second-rotated-glyph');
      await key('F2',113);
      const editor=ui(paper+' .pdf-inline-text-input');
      await until(()=>evaluate('document.activeElement==='+editor),'edit rotated instance');
      await evaluate(editor+'.setSelectionRange(9,10)');
      await call('Input.insertText',{text:'8'});
      assert.equal(await evaluate(editor+'.value'),changed);
      await shot('rotated-draft');
      await key('Enter',13);
    },
    agent:({target})=>({kind:'pdf.replaceText',target:target.editTarget,pageNumber:1,flow:'preserve-position',replacements:[{start:9,end:10,text:'8'}]}),
    compare:(a,b)=>assert.deepEqual(a.target.transform,b.target.transform),
  });
}
