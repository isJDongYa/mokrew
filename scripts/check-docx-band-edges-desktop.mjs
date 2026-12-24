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
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';

export const tripleDragFixtures=['docx-16-character-formatting.docx'];
export const bandEdgeFixtures=['docx-46-cedar-well-input-clipboard.docx'];
const para=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const selection=()=>{
  const s=getSelection();
  const edge=(node,offset)=>{
    const owner=(node instanceof Element?node:node.parentElement).closest('p[data-paragraph]');
    if(!owner)return;
    const prefix=new Range();prefix.selectNodeContents(owner);prefix.setEnd(node,offset);
    return {id:owner.dataset.paragraph,offset:prefix.toString().length};
  };
  return {text:s.toString(),anchor:edge(s.anchorNode,s.anchorOffset),focus:edge(s.focusNode,s.focusOffset),
    direction:s.direction,collapsed:s.isCollapsed};
};
function tools(context) {
  const {call,evaluate}=context;
  // Chromium requires both button and buttons on captured drag moves.
  const mouse=(type,point,clickCount=1,held=false)=>call('Input.dispatchMouseEvent',{type,...point,
    ...(type==='mouseMoved'?{button:held?'left':'none',buttons:held?1:0}:{button:'left',buttons:type==='mousePressed'?1:0,clickCount})});
  const down=(point,n)=>mouse('mousePressed',point,n);
  const up=(point,n)=>mouse('mouseReleased',point,n);
  const move=(point,held)=>mouse('mouseMoved',point,1,held);
  const click=async(point,n)=>{await down(point,n);await up(point,n)};
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  return {...localDocxDriver(context),down,up,move,click,idle,read:()=>evaluate('('+selection+')()')};
}

export async function checkTripleDrag(context) {
  const {project,resize,mouseClick,shot,until,evaluate,passed}=context;
  const [name]=tripleDragFixtures,src=assertTestCopy(project,name);
  const {scenario,status,word,down,up,move,click,idle,read,record}=tools(context);
  const clip=await installMemoryClipboard(context);
  try {
    await resize(1520,956);
    await scenario(name);
    const base=await word(),history=(await status()).cursor;
    const i=base.blocks.findIndex(b=>b.text==='START  alpha gauge omega  END');
    const [previous,linked]=base.blocks.slice(i-1,i+1);
    assert.equal(previous.text,'Gauge observation');
    const points=await evaluate(`(()=>{
      const link=document.querySelector('a[data-word-direct-link="#CalibrationProcedure"]');
      const prior=document.querySelector(${JSON.stringify(para(previous.id))});
      link.scrollIntoView({block:'center',behavior:'instant'});
      const center=n=>{const r=new Range();r.selectNodeContents(n);const b=r.getClientRects()[0];return {x:b.left+b.width/2,y:b.top+b.height/2}};
      window.docxTripleJumps=[];
      document.addEventListener('selectionchange',window.docxTripleWatcher=()=>{
        if(getSelection().toString()===${JSON.stringify(previous.text)})window.docxTripleJumps.push('bookmark');
      });
      return {from:center(link),to:center(prior),hash:location.hash,scroll:document.querySelector('.document-body').scrollTop};
    })()`);
    const data={name,source:src.hash,points,history};
    await move(points.from);
    await click(points.from,1);
    await idle();
    data.single=await read();
    assert.equal(data.single.anchor.id,linked.id);
    await click(points.from,2);
    await idle();
    data.double=await read();
    assert.equal(data.double.text,'gauge');
    await down(points.from,3);
    data.triple=await read();
    record('triple-drag',null,data);
    assert.equal(data.triple.text,linked.text);
    assert.deepEqual(data.triple.anchor,{id:linked.id,offset:0});
    assert.deepEqual(data.triple.focus,{id:linked.id,offset:linked.text.length});
    await shot('triple-drag-current');
    await move(points.to,true);
    await up(points.to,3);
    await idle();
    data.dragged=await read();
    record('triple-drag',null,data);
    assert.equal(data.dragged.direction,'backward');
    assert.deepEqual(data.dragged.anchor,data.triple.focus);
    assert.deepEqual(data.dragged.focus,{id:previous.id,offset:0});
    assert.deepEqual(data.dragged.text.split(/\n+/u),[previous.text,linked.text]);
    data.navigation=await evaluate('({hash:location.hash,scroll:document.querySelector(".document-body").scrollTop,jumps:window.docxTripleJumps})');
    assert.deepEqual(data.navigation,{hash:points.hash,scroll:points.scroll,jumps:[]});
    await shot('triple-drag-backwards');
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="复制"]:enabled');
    const copied=await until(async()=>{const v=await clip.read();return v['text/html']&&v},'rich text from the in-memory clipboard');
    data.plain=copied['text/plain'].replaceAll('\r\n','\n');
    data.rich=await evaluate(`(()=>{
      const t=document.createElement('template');t.innerHTML=${JSON.stringify(copied['text/html'])};
      const items=t.content.querySelector('[data-echo-word-selection]');
      return Array.from(items?.children??[],p=>({text:p.textContent,links:Array.from(p.querySelectorAll('a'),a=>{
        const r=new Range();r.selectNodeContents(p);r.setEndBefore(a);
        return {text:a.textContent,href:a.getAttribute('href'),start:r.toString().length,end:r.toString().length+a.textContent.length};
      })}));
    })()`);
    record('triple-drag',null,data);
    assert.deepEqual(data.plain.split('\n'),[previous.text,linked.text]);
    assert.deepEqual(data.rich,[{text:previous.text,links:[]},{text:linked.text,links:[
      {text:' gauge ',href:'#CalibrationProcedure',start:12,end:19}]}]);
    assert.equal((await status()).cursor,history);
    assert.equal(src.check(),src.hash);
    passed('UI-E027');
  } finally {
    await evaluate('document.removeEventListener("selectionchange",window.docxTripleWatcher);delete window.docxTripleWatcher;delete window.docxTripleJumps');
    await clip.dispose();
  }
}

export async function checkBandEdge(context) {
  const {project,evaluate,shot,until,passed}=context;
  const [name]=bandEdgeFixtures,src=assertTestCopy(project,name);
  const {status,word,down,up,move,click,idle,read,record,clickGlyph,cursor}=tools(context);
  const test=probe(context,name);
  // D071 has only short single-line body paragraphs. Narrow just one
  // paragraph in the project copy, keeping its text and all run boundaries.
  const anchor='<w:p w14:paraId="00004602">';
  test.prepare(xml=>{
    assert.equal(xml.split(anchor).length,2);
    return xml.replace(anchor,anchor+'<w:pPr><w:ind w:right="7560"/></w:pPr>');
  });
  const input=src.check();
  assert.notEqual(input,src.hash);
  await test.open();
  const base=await word(),history=(await status()).cursor;
  const [a,b,c]=base.blocks.slice(1,4);
  assert.deepEqual([a.text,b.text,c.text],['Alpha bravo charlie delta','Break here: keep the bold witness','Soft break witness']);
  const measurements=await evaluate(`(()=>{
    const rows=${JSON.stringify([a.id,b.id,c.id].map(para))}.map(q=>document.querySelector(q));
    const page=rows[0].closest('.office-page');
    const box=page.getBoundingClientRect();
    const x=box.left+parseFloat(getComputedStyle(page).paddingLeft)*box.width/page.offsetWidth-8;
    return rows.map(p=>{
      const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      const lines=[];
      while(walker.nextNode()){
        const node=walker.currentNode;
        for(let i=0;i<node.length;i++){
          const range=new Range();
          range.setStart(node,i);range.setEnd(node,i+1);
          const r=range.getBoundingClientRect(),y=r.top+r.height/2;
          if(!lines.length||Math.abs(lines.at(-1).y-y)>3) lines.push({x,y,text:''});
          lines.at(-1).text+=node.data[i];
        }
      }
      return lines;
    });
  })()`);
  const data={name,source:src.hash,input,rightIndentTwips:7560,history,measurements};
  const log=()=>record('band-edge',null,data);
  log();
  assert.ok(measurements[0].length>=2,'single and double clicks must be distinguishable');
  const at=({x,y})=>({x,y});
  const first=at(measurements[0][0]),wrap=at(measurements[0][1]);
  const next=at(measurements[1][0]),last=at(measurements[2][0]);
  const hover=p=>evaluate(`(()=>{
    const el=document.elementFromPoint(${p.x},${p.y});
    return {band:document.querySelector('.document-body').hasAttribute('data-word-selection-band'),cursor:getComputedStyle(el).cursor};
  })()`);
  await move({x:first.x+28,y:first.y});
  await move(first);
  await idle();
  data.hint=await hover(first);
  log();
  assert.ok(data.hint.band&&data.hint.cursor==='e-resize');
  await click(first);
  data.line=await read();
  log();
  assert.equal(data.line.text.trimEnd(),measurements[0][0].text.trimEnd());
  assert.ok(data.line.text.length<a.text.length);
  assert.deepEqual(data.line.anchor,{id:a.id,offset:0});
  await shot('band-edge-line');
  await click(first,2);
  data.paragraph=await read();
  log();
  assert.equal(data.paragraph.text,a.text);
  assert.deepEqual(data.paragraph.focus,{id:a.id,offset:a.text.length});
  await shot('band-edge-paragraph');
  await clickGlyph(para(a.id),3);
  await move(first);
  await idle();
  data.dragHint=await hover(first);
  await down(first);
  data.fixed=await read();
  log();
  assert.deepEqual(data.fixed.anchor,data.line.anchor);
  assert.equal(data.fixed.text,data.line.text);
  data.drag=[];
  for(const [point,p] of [[wrap,a],[next,b],[last,c]]) {
    await move(point,true);
    await idle();
    const state=await read();
    data.drag.push(state);
    log();
    assert.deepEqual(state.anchor,data.line.anchor);
    assert.deepEqual(state.focus,{id:p.id,offset:p.text.length});
    assert.equal(state.direction,'forward');
  }
  await up(last);
  await idle();
  data.joined=await read();
  assert.deepEqual(data.joined.text.split(/\n+/u),[a.text,b.text,c.text]);
  assert.deepEqual(data.joined.anchor,data.line.anchor);
  await shot('band-edge-downward');
  const inside={x:first.x+36,y:first.y};
  await move(inside);
  await idle();
  data.restored=await hover(inside);
  log();
  assert.equal(data.restored.band,false);
  assert.equal(data.restored.cursor,'text');
  await clickGlyph(para(a.id),3);
  await until(async()=>(await cursor())?.id===a.id,'ordinary paper caret on the first line');
  data.caret=await cursor();
  assert.equal(data.caret.offset,3);
  assert.ok((await read()).collapsed);
  assert.equal((await status()).cursor,history);
  assert.equal(src.check(),input);
  await shot('band-edge-restored');
  log();
  passed('UI-E028');
}
