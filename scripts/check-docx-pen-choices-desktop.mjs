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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
const ribbon='.document-ribbon:not([hidden]) ';
const tab=name=>ribbon+'[data-office-tab="'+name+'"]';
const button=label=>'button[aria-label="'+label+'"]';
const item=label=>'[role^="menuitem"][aria-label="'+label+'"]';
const para=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const palette='.word-font-palette[role=dialog] ';
const selector=ribbon+button('框线颜色');
const drawing=mode=>'[data-word-table-border-tool="'+mode+'"]';
const stroke=mode=>'[data-word-table-border-preview="'+mode+'"] > span';
const esc=async d=>{await d.press('Escape','Escape',27);await d.idle()};
const rgb=color=>'rgb('+color.slice(1).match(/../g).map(n=>parseInt(n,16)).join(', ')+')';

export async function tableSession(c,key){
  const name=book[0],t=probe(c,name),events=[];
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const d=pictures({...c,evaluate});
  copyFileSync(join(c.project,name),join(c.savedChecklistSamples,'input-'+name));
  const note=(label,data)=>{
    console.log(label,JSON.stringify(data).slice(0,160));
    events.push({label,...data});t.report(key,{events,name});
  };
  await t.open();
  const body=(await t.read({scope:'body',limit:100})).items;
  const id=body.find(b=>b.type==='table').id;
  const table=async()=>{const {nodeRef,...view}=await t.read({scope:'table',id,limit:60,explainFormat:true});return view};
  const original=await table();
  const cell=(r,c)=>original.items[r].cells[c];
  const loc=(r,c)=>para(cell(r,c).firstBlock.id);
  const detail=async(r,c)=>{
    const {nodeRef,...view}=await t.read({scope:'cell',id:cell(r,c).id,explainFormat:true});
    return view;
  };
  async function choose(r,c,mode='table-style'){
    const selector=loc(r,c);
    await d.clickGlyph(selector,1);await d.idle();
    await d.click(tab(mode));await d.observe(tab(mode)+'[aria-selected=true]');
  }
  async function pointer(type,p,button='left'){
    await c.call('Input.dispatchMouseEvent',{type,...p,button,clickCount:1,buttons:button==='none'||type==='mouseReleased'?0:1});
    await d.idle();
  }
  const wait=n=>c.until(async()=>(await d.status()).cursor===n,'table transaction depth '+n);
  const history=async(label,n)=>{await d.history(label);await wait(n);await d.idle()};
  const resume=async()=>{
    const edit='button.document-mode[aria-label="编辑"]';
    if(await d.node(edit,'!!n'))await d.click(edit);
    await d.observe('.document-body .office-page p[data-word-paper-text]');
  };
  return {d,t,body,note,original,cell,loc,detail,choose,pointer,wait,history,table,resume};
}
async function test(c,key){
  const {d,t,body,note,original,loc,detail,choose,pointer,wait,history,table}=await tableSession(c,key);
  const read=async label=>{
    const cells=await Promise.all([[7,0],[8,0],[7,1],[8,1]].map(([r,c])=>detail(r,c)));
    note(label,{cells});assert.deepEqual(await table(),original);
    return cells;
  };
  const prior=await read('before');
  await choose(8,0);
  const toggle=async mode=>{
    await d.tool(mode==='draw'?'绘制边框':'擦除边框');await d.observe(drawing(mode));
    assert.equal(await d.node(drawing(mode==='draw'?'erase':'draw'),'!!n'),false);
  };
  const open=async()=>{
    await d.tool('框线颜色');await d.observe(palette+'button[data-word-theme-color]');
    const groups=await d.node(palette.trim(),`Array.from(n.querySelectorAll('fieldset'),g=>({title:g.querySelector('legend').innerText,columns:getComputedStyle(g).gridTemplateColumns,colors:Array.from(g.querySelectorAll('button'),b=>b.title)}))`);
    note('palette',{groups});assert.equal(groups[0].colors.length,60);assert.equal(groups[1].colors.length,10);
    assert.ok(groups[0].columns.startsWith('repeat(10,')||groups[0].columns.split(' ').length===10);
  };
  const indicator=async()=>{
    const info=await d.node(selector,'({value:n.dataset.wordPenColor,color:n.style.getPropertyValue("--office-swatch")})');
    note('indicator',info);assert.equal(info.value==='auto'?'#000000':info.value.toUpperCase(),info.color.toUpperCase());return info.value.toUpperCase();
  };
  const fill=async apply=>{
    await open();await d.click(palette+button('更多颜色'));
    const hex=palette+'input[aria-label="十六进制颜色"]';
    await d.node(hex,'(n.select(),n.focus())');await d.typing('#285F3D');await d.idle();
    assert.equal(await d.node(palette+'.word-custom-color-sample','getComputedStyle(n).backgroundColor'),rgb('#285F3D'));
    await c.shot(key+'-custom-'+apply);
    await d.click(palette+button(apply?'确定':'取消'));
  };
  if(key==='penCustom'){
    const before=await indicator();await fill(false);
    assert.equal(await indicator(),before);assert.deepEqual(await read('cancel'),prior);await fill(true);
  }else if(key==='penTheme'){
    await open();await c.shot(key+'-palette');
    const swatch=await d.node(palette.trim(),`Array.from(n.querySelectorAll('[data-word-theme-color="accent1"][data-word-shade]')).at(-1).ariaLabel`);
    await d.click(palette+button(swatch));
  }else{
    await d.tool('框线宽度');await d.click(item('3 磅'));
    await open();await c.shot(key+'-palette');await d.click(palette+button('#FF0000'));
  }
  await d.idle();
  const ink=()=>c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),n=>({label:n.dataset.wordPenColor,style:n.style.getPropertyValue("--office-swatch"),box:n.getBoundingClientRect().toJSON()}))');
  note('pen controls',{buttons:await ink()});
  await c.until(async()=>(await ink()).some(s=>s.label!=='auto'),'updated line color');
  const color=await indicator();
  if(key==='penCustom')assert.equal(color,'#285F3D');
  else if(key==='penTheme')assert.ok(color!=='#000000'&&color!=='#405A73');
  else assert.equal(color,'#FF0000');
  await c.shot(key+'-indicator');
  await toggle('draw');
  const draw=async(i,mode='draw')=>{
    const box=await d.node(loc(8,i),'n.closest("td,th").getBoundingClientRect().toJSON()');
    const at=x=>({x:box.left+box.width*x,y:box.top+1});
    const depth=(await d.status()).cursor;
    await pointer('mouseMoved',at(.2),'none');await d.observe(stroke(mode));
    await pointer('mousePressed',at(.2));await pointer('mouseMoved',at(.82));
    const line=await d.node(stroke(mode),'n.style.borderTop');
    note('preview-'+mode+'-'+i,{line,box});
    if(mode==='draw')assert.ok(line.includes(rgb(color)));
    await c.shot(key+'-'+mode+'-'+i);await pointer('mouseReleased',at(.82));
    await wait(depth+1);
    const result=await read(mode+'-'+i);
    for(const [pos,edge] of [[2*i,'bottom'],[2*i+1,'top']]){
      const border=result[pos].borders[edge];
      assert.equal(border.style,mode==='draw'?'single':'nil');
      if(mode==='draw'){
        assert.equal(border.color.toUpperCase(),color);
        if(key==='penRed')assert.equal(border.size,3);
      }
    }
    return result;
  };
  let expected=await draw(0),undo=prior;
  assert.deepEqual(expected.slice(2),prior.slice(2));
  if(key==='penRed'){
    undo=expected;
    expected=await draw(1);
    assert.deepEqual(expected.slice(0,2),undo.slice(0,2));
  }
  await esc(d);
  const depth=(await d.status()).cursor;
  await history('撤销',depth-1);assert.deepEqual(await read('undo'),undo);
  await history('重做',depth);assert.deepEqual(await read('redo'),expected);
  if(key==='penRed'){
    await choose(8,0);await toggle('draw');await toggle('erase');
    const erased=await draw(0,'erase');
    assert.deepEqual(erased.slice(2),expected.slice(2));
    await esc(d);
    await history('撤销',depth);assert.deepEqual(await read('undo-erase'),expected);
    await history('重做',depth+1);assert.deepEqual(await read('redo-erase'),erased);
    expected=erased;
    const point=await c.mousePoint(loc(8,0));await pointer('mouseMoved',point,'none');
    await d.observe('.word-table-handles:not([hidden]) [data-word-table-handle=resize]:not([hidden])');
    await c.shot('pen-handles-after-erase');
    await d.clickGlyph(para(body[0].id),2);await d.typing('值班');await wait(depth+2);
    assert.ok((await t.read({scope:'paragraph',id:body[0].id})).text.includes('值班'));
    await c.shot('pen-typing-after-erase');
  }
  await t.reopen();assert.deepEqual(await read('reopened'),expected);
  await d.node(loc(8,0),'n.scrollIntoView({block:"center"})');await d.idle();
  await c.shot(key+'-cold');
  if(key==='penRed')c.passed('UI-B077','UI-B110');
  else c.passed(key==='penTheme'?'UI-B109':'UI-B111');
}
export const penRed=c=>test(c,'penRed');
export const penTheme=c=>test(c,'penTheme');
export const penCustom=c=>test(c,'penCustom');

export async function tableDiagonal(c){
  const {d,t,note,detail,loc,choose,wait,history,table}=await tableSession(c,'diagonal');
  const dialog='dialog.word-settings[open] ';
  const start=(await d.status()).cursor;
  const initial=await detail(0,0),original=await table();
  note('original',{initial,original});
  await choose(0,0);
  await d.tool('编辑斜线表头');
  await d.observe('.word-diagonal-header-preview');
  for(const [key,value] of [['direction','diagonalDown'],['top','站点'],['bottom','编号'],['height','2.2'],['width','4.4']])
    await d.change(dialog+'[name="'+key+'"]',value);
  const preview=await d.node('.word-diagonal-header-preview','({direction:n.dataset.direction,labels:Array.from(n.children,e=>e.textContent)})');
  assert.deepEqual(preview,{direction:'diagonalDown',labels:['站点','编号']});note('preview',preview);
  await c.shot('diagonal-setting');
  await d.click(dialog+'button[type=submit]');
  await wait(start+1);
  const read=async label=>{
    const cell=await detail(0,0);
    const source=await table();
    const drawing=await d.node(loc(0,0),`(()=>{
      const parent=n.closest('td,th'),r=parent.getBoundingClientRect();
      return {image:getComputedStyle(parent).backgroundImage,w:r.width,h:r.height,
        labels:Array.from(parent.querySelectorAll('p'),p=>{
          const range=new Range();range.selectNodeContents(p);
          const b=range.getBoundingClientRect();
          return {left:b.left-r.left,right:b.right-r.left,top:b.top-r.top,bottom:b.bottom-r.top,text:p.textContent};
        })};
    })()`);
    note(label,{cell,source,drawing});
    assert.ok(cell.borders.diagonalDown&&!cell.borders.diagonalUp);
    assert.deepEqual(cell.items.map(p=>p.preview),['站点','编号']);
    assert.match(drawing.image,/linear-gradient\(to right top|linear-gradient\(to top right/);
    const [a,b]=drawing.labels;
    assert.ok(a.left>b.right&&a.bottom<=b.top+1&&a.right<=drawing.w&&b.left>=0&&b.bottom<=drawing.h+1);
    return cell;
  };
  const inserted=await read('edit');
  await c.shot('diagonal-edited');
  await history('撤销',start);
  assert.deepEqual(await table(),original);assert.deepEqual(await detail(0,0),initial);
  note('undo',{restored:initial});
  await history('重做',start+1);assert.deepEqual(await read('redo'),inserted);
  await t.reopen();
  await d.node(loc(0,0),'n.scrollIntoView({block:"center"})');await d.idle();
  assert.deepEqual(await read('reopened'),inserted);
  await c.shot('diagonal-reopened');c.passed('UI-B076');
}
