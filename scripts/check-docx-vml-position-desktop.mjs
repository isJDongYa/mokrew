import assert from 'node:assert/strict';
import {open,page,q} from './check-docx-story-paper-desktop.mjs';
import {files} from './check-docx-vml-resize-desktop.mjs';
export {files};

const square=page(1)+' [data-word-vml-shape="square-marker"]';
const background=page(1)+' [data-word-vml-shape="behind-marker"]';
const anchor='word:para:E0000001',prefix='Gate 65 ';
const ids=['square-marker','through-photo','tight-marker','top-band','behind-marker'];
const near=(a,b)=>assert.ok(Math.abs(a-b)<1.1,a+' vs '+b);
export async function vmlPosition(c){
  // Place the original margin marker behind body glyphs so that hit testing
  // actually has to choose between this object and a line of text.
  const t=await open(c,files[0],'vml-position',xml=>xml.replace(
    'mso-position-horizontal:left;mso-position-horizontal-relative:page;mso-position-vertical:absolute;mso-position-vertical-relative:page;margin-top:340pt;',
    'mso-position-horizontal:absolute;margin-left:108pt;mso-position-horizontal-relative:page;mso-position-vertical:absolute;mso-position-vertical-relative:page;margin-top:340pt;'));
  const {d,idle,log,test}=t;
  const mouse=(type,pt,button='left')=>c.call('Input.dispatchMouseEvent',{type,...pt,button,
    buttons:type==='mouseReleased'?0:button==='left'?1:2,clickCount:1});
  const drag=async(from,to)=>{
    await mouse('mousePressed',from);
    await mouse('mouseMoved',{x:(from.x+to.x)/2,y:(from.y+to.y)/2});
    await mouse('mouseMoved',to);await idle();
    await mouse('mouseReleased',to);await idle();
  };
  const bounds=()=>c.evaluate('('+function(selector){
    const shape=document.querySelector(selector),page=shape.closest('.office-page'),r=shape.getBoundingClientRect();
    const box=page.getBoundingClientRect(),scale=box.width/816;
    return {x:(r.left-box.left)/scale,y:(r.top-box.top)/scale,pt:{x:r.left+r.width/2,y:r.top+r.height/2},
      scale,wrap:shape.dataset.wordWrap,owner:shape.dataset.wordFloatingAnchor};
  }+')('+q(square)+')');
  const read=async label=>{
    await d.observe(square);
    const drawings=await Promise.all(ids.map(async id=>(await test.read({scope:'drawings',id})).item));
    const para=(await test.read({scope:'paragraph',id:anchor})).text;
    const box=await bounds(),item=drawings[0];
    const shape={x:item.horizontalOffset,y:item.verticalOffset,para};
    const neighbors=drawings.slice(1).map(({id,wrap,anchor,paragraphId,resourceId})=>({id,wrap,anchor,paragraphId,resourceId}));
    log(label,{shape,box,neighbors,anchor:item.anchor,offset:item.startOffset});
    assert.deepEqual(drawings.map(x=>x.wrap),['square','through','tight','top-bottom','none']);
    assert.ok(drawings.every(x=>x.paragraphId===anchor));
    assert.equal(item.startOffset,para.length);assert.equal(item.anchor.locked,true);
    assert.equal(box.owner,anchor);assert.equal(box.wrap,'square');
    assert.deepEqual([item.anchor.horizontal.relativeFrom,item.anchor.vertical.relativeFrom],['margin','page']);
    near(box.x,144+shape.x*4/3);near(box.y,shape.y*4/3);
    return {shape,neighbors};
  };
  await t.click('.word-zoom-controls button[aria-label="原始大小"]');
  const original=await read('input');
  let expected=original;
  const step=async (label,change,check)=>{
    await t.edit(change);
    const after=await read(label);
    assert.deepEqual(after.neighbors,original.neighbors);
    check(after.shape,expected.shape);
    await c.shot('vml-'+label);
    await t.round(async(stage,n)=>assert.deepEqual(await read(label+' '+stage),n?after:expected));
    expected=after;
  };
  const move=async()=>{const {pt,scale}=await bounds();await drag(pt,{x:pt.x+64*scale,y:pt.y+28*scale})};
  await step('drag',move,(s,p)=>{near(s.x-p.x,48);near(s.y-p.y,21);assert.equal(s.para,p.para)});
  await step('insert',async()=>{
    await d.clickGlyph(d.line('E0000001'),0);await d.typing(prefix);
  },(s,p)=>assert.deepEqual(s,{...p,para:prefix+p.para}));
  await step('dialog',async()=>{
    const {pt}=await bounds();
    await mouse('mousePressed',pt,'right');await mouse('mouseReleased',pt,'right');
    await t.click('[role=menuitem][aria-label="图形大小与旋转…"]');
    await d.fill('horizontalOffset','76');await d.fill('verticalOffset','119');
    await c.shot('vml-position-input');
    await d.submit();
  },(s,p)=>assert.deepEqual(s,{...p,x:76,y:119}));
  await step('key',async()=>{
    const {pt}=await bounds();
    await mouse('mousePressed',pt);await mouse('mouseReleased',pt);await idle();
    await d.press('ArrowRight','ArrowRight',39);
  },(s,p)=>assert.deepEqual(s,{...p,x:p.x+1}));
  const overlap=await c.evaluate('('+function(selector){
    const behind=document.querySelector(selector),box=behind.getBoundingClientRect();
    const nodes=behind.closest('.office-page').querySelectorAll('p[data-paragraph]');
    for(const p of nodes){
      const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      while(walker.nextNode()){
        const text=walker.currentNode;
        for(const m of text.data.matchAll(/[A-Za-z]{4,}/gu)){
          const r=new Range();r.setStart(text,m.index);r.setEnd(text,m.index+m[0].length);
          const rect=r.getBoundingClientRect(),y=(rect.top+rect.bottom)/2;
          if(y<box.top||y>box.bottom||rect.left<box.left||rect.right>box.right||rect.width<10)continue;
          return {from:{x:rect.left+.4,y},to:{x:rect.right-.4,y},text:m[0],
            hit:p.contains(document.elementFromPoint(rect.left+1,y)),layer:behind.parentNode.dataset.wordFloatPlane};
        }
      }
    }
  }+')('+q(background)+')');
  log('overlap',{overlap});assert.ok(overlap?.hit);assert.equal(overlap.layer,'behind');
  await drag(overlap.from,overlap.to);
  const selection=await c.evaluate('getSelection().toString()');log('selected',{selection});
  assert.equal(selection,overlap.text);await c.shot('vml-behind-selection');
  const {changed}=await t.save();
  assert.deepEqual(changed,['word/document.xml']);assert.deepEqual(await read('reopen'),expected);
  await c.shot('vml-position-reopened');c.passed('UI-J061');
}
