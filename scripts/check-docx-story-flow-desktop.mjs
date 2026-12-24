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
import {flowXml,name,origin,text,revised,chain} from './docx-story-flow.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const files=[name];
const paper='.document-body .office-page ';
const frame=i=>paper+'[data-text-box-story="7"][data-text-box-sequence="'+i+'"]';
const first=frame(0)+' [data-word-box-paragraph="0"]';
const grid=paper+'table[data-word-table]';
const cell=grid+' [data-word-column="0"] p[data-word-paper-text]';
const table=w=>w.blocks.find(b=>b.type==='table');
const shape=(w,id)=>w.blocks.find(b=>b.drawingId===id);
const read=(c,fn,...args)=>c.evaluate('('+fn.toString()+')('+args.map(v=>JSON.stringify(v)).join(',')+')');
const idle=c=>c.evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
async function start(c,mode){
  const guard=assertTestCopy(c.project,name),t=probe(c,name);
  if(mode)t.prepare(xml=>flowXml(xml,mode));
  const input=guard.check();
  await t.open();
  const d=localDocxDriver(c);
  await d.observe(first);
  await idle(c);
  return {t,d,guard,input};
}

// A saved tab always reopens in reading mode. Read the cold story before
// entering edit mode to check its editor-only paragraph and drawing IDs.
async function reopenForEditing(c,d,t) {
  await t.reopen();
  await d.observe(first);
  t.report('cold-story', {sheet:await read(c,frames),text:logical(await d.word())});
  await c.mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe(frame(0)+'[data-word-text-box="71"]');
  await idle(c);
}

function layout(selector){
  const p=document.querySelector(selector);
  p.scrollIntoView({block:'center',behavior:'instant'});
  const nodes=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),glyphs=[],runs=[];
  const range=new Range();
  for(let n;n=nodes.nextNode();){
    const style=getComputedStyle(n.parentElement);
    runs.push({s:n.data,direction:style.direction,bidi:style.unicodeBidi});
    for(let i=0;i<n.length;i++){
      range.setStart(n,i);range.setEnd(n,i+1);
      const box=range.getBoundingClientRect();
      glyphs.push({text:n.data[i],x:box.x+box.width/2,y:box.y+box.height/2});
    }
  }
  return {id:p.dataset.paragraph,text:p.textContent,dir:getComputedStyle(p).direction,
    writingMode:getComputedStyle(p).writingMode,runs,glyphs};
}
const sampleTable=selector=>{
  const t=document.querySelector(selector);
  return {dir:getComputedStyle(t).direction,cells:[...t.rows[0].cells].map(node=>{
    const p=node.querySelector('p'),b=node.getBoundingClientRect();
    return {column:Number(node.dataset.wordColumn),x:b.left,width:b.width,
      text:p.textContent,dir:getComputedStyle(p).direction,id:p.dataset.paragraph};
  })};
};

async function geometry(c,d,t,label,expectedBox,expectedCell){
  await d.expect(first,expectedBox);
  await d.expect(cell,expectedCell);
  const word=await d.word(),ast=table(word);
  const box=await read(c,layout,first),row=await read(c,layout,cell),gridInfo=await read(c,sampleTable,grid);
  t.report('direction-'+label,{box,row,gridInfo,widths:ast.columnWidths});
  assert.equal(shape(word,'71').box.paragraphs[0].text,expectedBox);
  assert.equal(box.id,'71/paragraph/0');
  assert.equal(ast.rows[0].cells[0].blocks[0].text,expectedCell);
  assert.equal(row.id,ast.rows[0].cells[0].blocks[0].id);
  assert.equal(gridInfo.dir,'rtl');
  const [a,b]=gridInfo.cells;
  assert.deepEqual([a.column,b.column,a.text,b.text,a.dir,b.dir],[0,1,expectedCell,'Control','rtl','ltr']);
  assert.ok(a.x>b.x);
  for(const p of [box,row]){
    assert.equal(p.dir,'rtl');assert.equal(p.writingMode,'horizontal-tb');
    const x=p.glyphs.map(g=>g.x);
    assert.ok(x[0]>x[1]&&x[1]>x[2]&&x[2]>x[7]&&x[4]<x[5]&&x[5]<x[6]&&x[6]<x[7]&&x[4]>x[8]&&x[8]>x[10]);
    assert.ok(p.runs.some(r=>r.s==='،'&&r.direction==='rtl'&&r.bidi==='isolate-override'));
    assert.equal(p.runs.filter(r=>r.direction==='ltr').map(r=>r.s).join(''),p.text.slice(4,8));
  }
  for(const value of new Set([expectedBox,expectedCell])){
    const hits=(await t.read({scope:'search',storyId:'*',query:value})).items;
    const expected=[...(expectedBox===value?[chain]:[]),...(expectedCell===value?['word:story:body']:[])];
    assert.deepEqual(hits.map(h=>h.storyId).sort(),expected.sort());
  }
  return {box,row};
}

async function change(c,d,t,where,selector,id){
  const stops=[];
  const caret=async offset=>{
    const actual=await c.until(async()=>{
      const at=await d.cursor();
      if(at?.id===id&&at.offset===offset&&at.visible)return at;
    },where+' logical caret '+offset);
    stops.push(actual);
  };
  await d.clickGlyph(selector,1);await caret(1);
  await d.press('ArrowLeft','ArrowLeft',37);await caret(2);
  await d.press('ArrowRight','ArrowRight',39);await caret(1);
  await d.clickGlyph(selector,5);await caret(5);
  await d.press('ArrowRight','ArrowRight',39);await caret(6);
  await d.press('ArrowLeft','ArrowLeft',37);await caret(5);
  await d.press('ArrowRight','ArrowRight',39,8);
  const selection=await c.evaluate('getSelection().toString()');
  assert.equal(selection,'2');
  const copied=await read(c,()=>{
    const data=new DataTransfer();
    document.querySelector('.document-body').dispatchEvent(new ClipboardEvent('copy',
      {clipboardData:data,bubbles:true,cancelable:true}));
    return data.getData('text/plain');
  });
  assert.equal(copied,selection);
  t.report(where+'-caret',{id,stops,selection,copied});
  await c.shot(where+'-selection');
  await d.typing('8');await d.expect(selector,revised);
  await d.history('撤销');await d.expect(selector,text);
  await d.history('重做');await d.expect(selector,revised);
}

// Drag the shared rule to the left. Logical column zero is physically on
// the right, so it must grow and its neighbour must shrink by the same amount.
async function drag(c,d,t){
  const widths=async()=>table(await d.word()).columnWidths;
  const initial=await widths(),before=await read(c,sampleTable,grid);
  const from=await read(c,selector=>{
    const td=document.querySelector(selector).rows[0].cells[0];
    td.scrollIntoView({block:'center',behavior:'instant'});
    const r=td.getBoundingClientRect();return {x:r.left+1,y:r.top+r.height/2};
  },grid);
  const to={...from,x:from.x-24};
  const mouse=(type,at,buttons)=>c.call('Input.dispatchMouseEvent',
    {type,...at,buttons,button:type==='mouseMoved'&&!buttons?'none':'left',...(type==='mouseMoved'?{}:{clickCount:1})});
  await mouse('mouseMoved',from,0);
  await mouse('mousePressed',from,1);
  try{
    await mouse('mouseMoved',to,1);
    await d.observe('.word-column-guide .word-table-resize-value');
    await c.shot('rtl-table-column');
  }finally{await mouse('mouseReleased',to,0)}
  const changed=await c.until(async()=>{
    const w=await widths();if(w[0]>initial[0]&&w[1]<initial[1])return w;
  },'visual right column grew');
  await idle(c);
  const after=await read(c,sampleTable,grid);
  t.report('rtl-table-widths',{initial,changed,before,after,from,to});
  assert.ok(Math.abs(initial[0]+initial[1]-changed[0]-changed[1])<.1);
  assert.ok(after.cells[0].width>before.cells[0].width&&after.cells[1].width<before.cells[1].width);
  await d.history('撤销');
  await c.until(async()=>JSON.stringify(await widths())===JSON.stringify(initial),'restore original column grid');
  await idle(c);
}

export async function direction(c){
  const {t,d,guard,input}=await start(c,'bidi');
  const {box,row}=await geometry(c,d,t,'input',text,text);
  await c.shot('bidi-layout');
  await drag(c,d,t);
  await change(c,d,t,'box',first,box.id);
  await geometry(c,d,t,'box',revised,text);
  await change(c,d,t,'cell',cell,row.id);
  await geometry(c,d,t,'both',revised,revised);
  await reopenForEditing(c,d,t);
  await geometry(c,d,t,'reopened',revised,revised);
  const saved=guard.check();assert.notEqual(saved,input);
  t.report('direction-files',{source:guard.hash,input,saved});
  await c.shot('bidi-reopened');
  c.passed('LY-06','OB-04');
}

function frames(){
  return [...document.querySelectorAll('.document-body .office-page [data-text-box-story="7"]')].map(f=>{
    const story=f.querySelector('.word-text-box-story');
    return {id:f.dataset.wordTextBox,seq:Number(f.dataset.textBoxSequence),issue:f.dataset.wordLinkIssue,
      title:f.title,description:f.getAttribute('aria-description'),overflow:f.hasAttribute('data-word-box-overflow'),
      width:story.clientWidth,height:story.clientHeight,scrollWidth:story.scrollWidth,scrollHeight:story.scrollHeight,
      rows:[...story.querySelectorAll('[data-word-box-paragraph]')].map(p=>({
        id:p.dataset.paragraph,index:Number(p.dataset.wordBoxParagraph),start:Number(p.dataset.wordBoxStart),
        end:Number(p.dataset.wordBoxEnd),text:p.textContent,
      }))};
  }).sort((a,b)=>a.seq-b.seq);
}
const logical=w=>shape(w,'71').box.paragraphs.map(p=>p.text);
const signature=list=>list.map(f=>f.rows.map(p=>[p.index,p.start,p.end]));
async function evidence(c,t,d,label,expected,over,gap=false){
  const sheet=await c.until(async()=>{
    const w=await d.word();
    if(JSON.stringify(logical(w))!==JSON.stringify(expected))return;
    const f=await read(c,frames);
    if(f.length!==2||f[0].overflow!==over[0]||f[1].overflow!==over[1]||
       f.flatMap(x=>x.rows.map(p=>p.text)).join('')!==expected.join(''))return;
    return f;
  },label+' story text and overflow');
  t.report(label,sheet);
  assert.deepEqual(sheet.map(f=>[f.id,f.seq]),[['71',0],['72',gap?2:1]]);
  const lines=expected.map(()=>''),ids=new Set();
  for(const frame of sheet){
    assert.equal(frame.overflow,frame.scrollWidth>frame.width+1||frame.scrollHeight>frame.height+1);
    if(frame.overflow)assert.match(frame.title,/文字溢出|Text overflows/u);
    if(gap){
      assert.match(frame.issue,/断点或重复序号/u);
      assert.equal(frame.description,frame.issue);assert.ok(frame.title.includes(frame.issue));
    }else assert.equal(frame.issue,undefined);
    for(const p of frame.rows){
      assert.equal(p.id,'71/paragraph/'+p.index);
      assert.equal(p.start,lines[p.index].length);
      lines[p.index]+=p.text;assert.equal(p.end,lines[p.index].length);
    }
  }
  assert.deepEqual(lines,expected);
  for(const query of expected){
    const hits=(await t.read({scope:'search',storyId:'*',query})).items.filter(hit=>hit.storyId===chain);
    assert.equal(hits.length,1,query);ids.add(hits[0].paragraphId);
  }
  assert.equal(ids.size,expected.length);
  assert.equal(shape(await d.word(),'73').box.paragraphs[0].text,'Watcher');
  return sheet;
}

export async function overflow(c){
  const {t,d,guard,input}=await start(c);
  const expected=logical(await d.word());
  assert.equal(expected[0],origin);
  const fits=[false,false],spills=[false,true];
  const size=height=>({kind:'word.setImageProperties',drawingId:'72',height});
  const initial=await evidence(c,t,d,'two-frames',expected,fits);
  assert.ok(initial.every(f=>f.rows.length));
  await t.edit(size(24));
  const clipped=await evidence(c,t,d,'overflow',expected,spills);
  assert.deepEqual(signature(clipped),signature(initial));
  await c.shot('story-overflow');
  await d.history('撤销');
  await evidence(c,t,d,'restore-fit',expected,fits);
  await d.history('重做');
  await evidence(c,t,d,'redo-overflow',expected,spills);
  const prefix='Verify the upstream pressure and obtain the gate clearance before updating each of the numbered valve operations. Check all entries against the planned level and record both measurements in the shift log. ';
  const changed=[prefix+origin,...expected.slice(1)];
  await t.edit({kind:'word.editTextBoxParagraph',drawingId:'71',paragraphIndex:0,startOffset:0,endOffset:0,text:prefix});
  const edited=await evidence(c,t,d,'story-inserted',changed,spills);
  assert.notDeepEqual(signature(edited),signature(initial));
  const tail=edited[1].rows[0];
  assert.ok(tail.index===0&&tail.start>0);
  assert.equal(edited[0].rows.at(-1).end,tail.start);
  await t.edit(size(230));
  const expanded=await evidence(c,t,d,'story-fit',changed,fits);
  assert.deepEqual(signature(expanded),signature(edited));
  await c.shot('story-fit');
  const continued=frame(1)+' [data-word-box-paragraph="0"]';
  await d.clickGlyph(continued,2);
  const at=await d.cursor();
  assert.equal(at?.id,tail.id);assert.equal(at.offset,tail.start+2);
  t.report('story-continuation',{tail,at});
  await reopenForEditing(c,d,t);
  const cold=await evidence(c,t,d,'story-reopen',changed,fits);
  assert.deepEqual(signature(cold),signature(expanded));
  const saved=guard.check();assert.notEqual(saved,input);
  t.report('story-files',{source:guard.hash,input,saved});
  await c.shot('story-fit-reopen');
  c.passed('OB-04');
}

export async function gap(c){
  const {t,d,guard,input}=await start(c,'gap');
  const before=await d.status(),lines=logical(await d.word());
  assert.equal(lines[0],origin);
  const broken=await evidence(c,t,d,'gap',lines,[true,false],true);
  assert.equal(broken[0].rows.length,lines.length);
  assert.equal(broken[1].rows.length,0);
  await d.clickGlyph(first,3);
  const at=await d.cursor();
  assert.equal(at?.id,'71/paragraph/0');assert.equal(at.offset,3);
  const after=await d.status();
  assert.equal(after.cursor,before.cursor);assert.equal(after.revision,before.revision);
  assert.equal(guard.check(),input);
  t.report('gap-files',{source:guard.hash,input,cursor:at,revision:after.revision});
  await c.shot('story-gap');
  c.passed('OB-04');
}
