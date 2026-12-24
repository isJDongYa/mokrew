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
import {typeInSlideShape} from './check-pptx-text-input.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import assert from 'node:assert/strict';
import {writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';

export const dragSamples=['arch07-P417-8c10f25f.pptx'];
const surface='.slide-surface[data-document-page="1"]:not([hidden])';
const target=surface+' [data-slide-text-object="slide:3"]';
const neighbor=surface+' [data-slide-text-object="slide:2"]';
export async function checkDragRevision(ctx){
  const {ui,evaluate,hit,call,shot,until,host,activeDocument,savedChecklistSamples}=ctx;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const move=(type,{x,y})=>call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const settle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const paper=()=>evaluate('(()=>{const surface='+ui(surface)+',n='+ui(neighbor)+',t='+ui(target)+';'+
    'if(!n)return;return {shape:t?.dataset.slideShape,translate:t?.style.translate,neighbor:n.style.cssText,'+
    'angle:n.style.rotate,revision:surface.dataset.astRevision,box:n.getBoundingClientRect().toJSON(),'+
    'live:[...surface.querySelectorAll("[data-slide-shape]")].filter(s=>!!s.style.translate).map(s=>s.dataset.slideShape)}})()');
  const drag={};
  let control;
  async function beforeAgent(){
      const revision=(await status()).astRevision;
      await until(()=>evaluate(ui(surface)+'.dataset.astRevision==='+JSON.stringify(String(revision))),'undo repaint');
      await settle();
      const start=await evaluate('(()=>{const n='+ui(target)+',b=n.getBoundingClientRect();'+
        'for(const dx of [.2,.3,.6,.7])for(const dy of [.4,.5,.6]){const x=b.left+b.width*dx,y=b.top+b.height*dy;'+
        'if(n.contains(document.elementFromPoint(x,y)))return {x,y}}})()');
      assert.ok(start);
      const end={x:start.x+71,y:start.y+38};
      drag.start=start;drag.end=end;drag.before=await paper();
      await move('mousePressed',start);
      await move('mouseMoved',{x:start.x+33,y:start.y+17});
      await move('mouseMoved',end);
      drag.pending=await until(async()=>{const p=await paper();return p?.translate?p:undefined},'group moved in preview');
      assert.equal(drag.pending.revision,drag.before.revision);
      assert.ok(drag.pending.live.includes('3'));
      await shot('group-drag-pending');
  }
  async function afterAgent(){
      const committed=await status();
      await move('mouseReleased',drag.end);
      await until(()=>evaluate('!'+ui(target)),'remove obsolete drag preview');
      await settle();
      drag.released=await paper();
      assert.deepEqual(drag.released.live,[]);
      assert.deepEqual(drag.released.box,drag.before.box);
      const done=await status();
      assert.equal(done.cursor,committed.cursor);
      assert.equal(done.revision,committed.revision);
      assert.equal(Number(drag.released.revision),done.astRevision);
      writeFileSync(join(savedChecklistSamples,'drag.json'),JSON.stringify({...drag,committed:committed.revision,final:done.revision},null,2));
  }
  if(process.env.MOKREW_PPTX_417_EDIT==='two-paragraphs'){
    const g=pptxGuideDesktopDriver(ctx);
    await ctx.resize(1620,970);
    const file=dragSamples[0];
    await g.open(file);
    const entries=[];
    const write=(phase,data)=>{
      entries.push({phase,...data});
      writeFileSync(join(savedChecklistSamples,'sequence.json'),JSON.stringify(entries,null,2));
      console.log(phase);
    };
    const invoke=async(name,input)=>{
      let r=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,name,input:{...input,id:await activeDocument()}});
      if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
      if(!r.ok)throw new Error(r.text);
      return r.value??JSON.parse(r.text);
    };
    const addr={slideId:'256',shapeId:'2'};
    const read=async phase=>{
      const reply=await invoke('document_read',{pptx:{scope:'text',detail:true,...addr}});
      const shape=await invoke('document_read',{pptx:{scope:'shape',detail:true,...addr,snapshot:reply.content.snapshot}});
      assert.equal(reply.content.snapshot,shape.content.snapshot);
      const result={state:await status(),reply,shape:shape.content.pptx.shape,
        paragraphs:reply.content.pptx.paragraphs.items.map(p=>p.text)};
      assert.equal(result.state.revision,reply.document.revision);
      write(phase,result);
      return result;
    };
    const act=async(phase,command)=>{
      const before=await status();
      await invoke('document_edit',{revision:before.revision,requestId:'drag-'+phase,command});
      assert.equal((await status()).cursor,before.cursor+1);
      const after=await read(phase);
      assert.equal(after.state.revision,before.revision+1);
      return after;
    };
    const paragraphs=['ALPHA','BRAVO'];
    const prepared=await act('second-paragraph',{kind:'presentation.setShapeText',...addr,
      paragraphs:paragraphs.map(text=>({runs:[{text}]}))});
    assert.deepEqual(prepared.paragraphs,paragraphs);
    await g.painted();
    await typeInSlideShape(ctx,surface,'2',11,'2');
    await until(async()=>(await status()).cursor===prepared.state.cursor+1,'author edited second paragraph');
    const edited=await read('author');
    assert.deepEqual(edited.paragraphs,['ALPHA','BRAVO2']);
    const bounds={...edited.shape.bounds,x:edited.shape.bounds.x+101600};
    const moved=await act('move',{kind:'presentation.setShapeTransform',...addr,bounds});
    assert.deepEqual(moved.shape.bounds,bounds);
    assert.deepEqual(moved.paragraphs,edited.paragraphs);
    const command={kind:'presentation.setShapeTextCharacters',...addr,
      replacements:[{paragraphIndex:1,runIndex:0,expected:'BRAVO',text:'rejected'}]};
    for(const revision of [prepared.state.revision,moved.state.revision]){
      await assert.rejects(invoke('document_edit',{revision,requestId:'stale-'+revision,command}),e=>{
        write('rejected',{revision,command,message:e.message});
        return /revision|stale|changed|mismatch|expected|conflict|版本|不匹配|过期|失效|冲突/i.test(e.message);
      });
      const stable=await read('unchanged');
      assert.equal(stable.state.revision,moved.state.revision);
      assert.equal(stable.state.historyNode,moved.state.historyNode);
      assert.deepEqual(stable.paragraphs,moved.paragraphs);
    }
    await beforeAgent();
    await act('remove-during-drag',{kind:'presentation.deleteShape',slideId:'256',shapeId:'3'});
    await afterAgent();
    await shot('after-release');
    for(const [label,delta] of [['撤销',0],['重做',1]]){
      await g.history(label);
      await until(async()=>(await status()).cursor===moved.state.cursor+delta,label);
      await g.painted();
      assert.equal(await evaluate('Boolean('+ui(target)+')'),!delta);
      assert.deepEqual((await read('history')).paragraphs,edited.paragraphs);
    }
    await ctx.saveDocument();
    copyFileSync(join(ctx.project,file),join(savedChecklistSamples,'continued.pptx'));
    await ctx.reopenSavedOffice(file,surface);
    await g.edit();
    const cold=await read('cold');
    assert.deepEqual(cold.shape.bounds,bounds);
    assert.deepEqual(cold.paragraphs,edited.paragraphs);
    assert.equal(await evaluate('Boolean('+ui(target)+')'),false);
    await typeInSlideShape(ctx,surface,'2',12,'3');
    await until(async()=>(await status()).dirty,'continued title');
    assert.deepEqual((await read('continued')).paragraphs,['ALPHA','BRAVO23']);
    await shot('reopened-and-edited');
    return;
  }
  await checkSessionDesktop(ctx,{
    name:dragSamples[0],surface,initial:true,changed:false,
    async show(expected){
      await until(()=>evaluate('Boolean('+ui(neighbor)+')&&!!'+ui(target)+'==='+expected),'group visibility '+expected);
    },
    async query(read){
      const reply=await read({pptx:{scope:'slide',page:1}}),{content}=reply;
      const slideId=content.pptx.slide.slideId;
      const marker=await read({pptx:{scope:'shape',slideId,shapeId:'2',snapshot:content.snapshot,detail:true}});
      const {bounds,text}=marker.content.pptx.shape;
      assert.equal(text,'ALPHA 417');
      control??=bounds;assert.deepEqual(bounds,control);
      const value=content.pptx.shapes.items.some(item=>item.shapeId==='3');
      return {value,reply,slideId,bounds};
    },
    async manual(){
      await hit('select group for deletion',target);
      await hit('home ribbon','.document-ribbon:not([hidden]) [role=tab][aria-label="开始"]');
      await hit('remove group','.document-ribbon:not([hidden]) button[aria-label="删除对象"]:enabled');
    },
    beforeAgent,afterAgent,
    agent:({slideId})=>({kind:'presentation.deleteShape',slideId,shapeId:'3'}),
  });
}
