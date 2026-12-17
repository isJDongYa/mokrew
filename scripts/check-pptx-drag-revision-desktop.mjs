import assert from 'node:assert/strict';
import {writeFileSync} from 'node:fs';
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
    async beforeAgent(){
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
    },
    agent:({slideId})=>({kind:'presentation.deleteShape',slideId,shapeId:'3'}),
    async afterAgent(){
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
    },
  });
}
