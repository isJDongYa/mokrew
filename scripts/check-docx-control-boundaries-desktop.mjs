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
// RV-10 uses only ordinary, unlocked form inputs and normal page selection.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {boundaryName,boundaryLevels,boundaryValues,boundaryForm} from './docx-control-boundary-sample.mjs';

export const controlEdgeFixtures=[boundaryName];
const main='word/document.xml',paper='.document-body .office-page';
const controls=w=>w.contentControls.map(c=>({id:c.contentControlId,tag:c.tag,text:c.text,level:c.level,parent:c.parentContentControlId}));
const summary=w=>Object.fromEntries(controls(w).map(c=>[c.tag,c.text]));
const idle=ctx=>ctx.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');

export async function checkControlEdges(ctx){
  const {project,evaluate,shot,until,passed,resize}=ctx;
  const d=localDocxDriver(ctx),test=probe(ctx,boundaryName),file=join(project,boundaryName);
  test.prepare(boundaryForm);
  const source=unzipSync(readFileSync(file));
  await resize(1510,968);
  await d.scenario(boundaryName);
  const initial=await d.word(),start=await d.status();
  const original=controls(initial),prefix='East';
  const report={original,events:[]};
  const record=()=>test.report('boundaries',report);
  record();
  assert.equal(original.length,11);
  const compare=async(label,index,state,reopened=false,caret)=>{
    await until(async()=>reopened||(await d.status()).cursor===start.cursor+index,'control history '+label);
    const word=await d.word(),items=controls(word);
    assert.deepEqual(items.map(({text,...rest})=>rest),original.map(({text,...rest})=>rest));
    const actual=summary(word);
    assert.deepEqual(actual,state);
    await idle(ctx);
    const status=await d.status();
    let point=await d.cursor();
    const event={label,history:status.cursor,dirty:status.dirty,point,values:actual};
    report.events.push(event);record();
    if (caret) {
      // The transaction cursor advances before the replacement paper is painted.
      // Wait for the real collapsed selection without moving or focusing it.
      const start=Date.now();
      await until(async()=>{
        point=await d.cursor();
        return point?.id===caret.id && point.offset===caret.offset && point.visible;
      },'restored control caret after '+label);
      event.settled={point,wait:Date.now()-start};
      record();
    }
    return point;
  };
  let state=summary(initial),step=0;
  const selectItem=async(tag,trailing,expected)=>{
    const owner=original.find(c=>c.tag===tag);
    const target=owner.level==='inline'?paper+' [data-word-control-id="'+owner.id+'"]':
      await evaluate(`(()=>{
        const el=Array.from(document.querySelectorAll('.document-body .office-page p[data-paragraph]')).find(p=>p.textContent===${JSON.stringify(expected)});
        return el?'.document-body .office-page p[data-paragraph="'+el.dataset.paragraph+'"]':null;
      })()`);
    assert.ok(target,tag+' '+expected);
    await d.observe(target);
    await evaluate('document.querySelector('+JSON.stringify(target)+').scrollIntoView({block:"center"})');
    await idle(ctx);
    const last=expected.length;
    const from=trailing?last-1:0;
    const to=from+1;
    const selected=await d.select(target,target,from,to,trailing);
    assert.equal(selected,trailing?'Z':'A');
    const position=await evaluate(`(()=>{
      const s=getSelection(),el=document.querySelector(${JSON.stringify(target)});
      const at=(node,offset)=>{
        const range=document.createRange();range.selectNodeContents(el);range.setEnd(node,offset);return range.toString().length;
      };
      return {owner:el.dataset.paragraph,anchor:at(s.anchorNode,s.anchorOffset),focus:at(s.focusNode,s.focusOffset),
        inside:el.contains(s.anchorNode)&&el.contains(s.focusNode)};
    })()`);
    assert.ok(position.inside);
    assert.deepEqual([position.anchor,position.focus],trailing?[last,from]:[0,1]);
    return {tag,owner:owner.id,edge:trailing?'last':'first',position,selected,from};
  };
  for(const [i,label] of boundaryValues.entries())for(const last of [false,true]){
    const tag=prefix+label,owner=original.find(c=>c.tag===tag);
    assert.equal(owner.level,boundaryLevels[i]);
    const previous=state;
    const fragment=state[tag].trimEnd().split('\n').at(last?-1:0);
    const sel=await selectItem(tag,last,fragment);
    report.events.push({selection:sel});record();
    if(!last)await shot('control-start-'+owner.level);
    else await shot('control-end-'+owner.level);
    const next=Object.fromEntries(Object.entries(state).map(([k,v])=>[k,
      [tag,'EastEntry','Entries'].includes(k)?v.replace(fragment,last?fragment.slice(0,-1):fragment.slice(1)):v]));
    await d.press(last?'Backspace':'Delete',last?'Backspace':'Delete',last?8:46);
    const point=await compare(tag+' '+sel.edge+' removed',++step,next,false,{id:sel.position.owner,offset:sel.from});
    assert.equal(point?.id,sel.position.owner);
    assert.equal(point?.offset,sel.from);
    await d.history('撤销');await compare(tag+' '+sel.edge+' undo',step-1,previous);
    await d.history('重做');await compare(tag+' '+sel.edge+' redo',step,next);
    state=next;
  }
  await test.reopen();
  await compare('reopened',0,state,true);
  const saved=unzipSync(readFileSync(file));
  report.changed=Object.keys({...source,...saved}).filter(path=>!source[path]||!saved[path]||!Buffer.from(source[path]).equals(Buffer.from(saved[path])));
  assert.deepEqual(report.changed,[main]);
  const xml=strFromU8(saved[main]);
  assert.equal(xml.match(/<w:sdt>/gu).length,11);
  assert.equal(xml.match(/<w:sdtEndPr>/gu).length,11);
  const readers=(await test.read({scope:'controls',limit:50})).items;
  for(const item of original)assert.equal(readers.find(c=>c.id===item.id)?.text,state[item.tag]);
  report.agentCount=readers.length;
  record();
  await shot('control-edges-reopened');
  passed('RV-10-edges');
}
