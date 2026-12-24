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
import {characters,handbook,typography} from './check-docx-character-width-desktop.mjs';

export {handbook,typography};

const modal='.word-settings-preview';
const panel='.form-popover form';
async function layout(c,mode){
  const mixed=mode==='mixed',key=mode+'-east';
  const {d,t,note,select,action,reopen,read,measure,menu,original,id,selector}=await characters(c,key,
    mixed?typography[0]:handbook[0],mixed?3:0);
  const base=original.text,face=original.runs[0],size=mixed?13:18;
  let before=await measure();
  const target=async end=>{
    const selected=await select(0,end);
    assert.equal(selected.replace(/[\r\n]/gu,''),base.slice(0,end));
  };
  const lookup=async(step,n)=>{
    const results=await t.read({scope:'search',query:base.slice(0,n)});
    const hit=results.items.find(row=>row.paragraphId===id);
    assert.ok(hit);assert.equal(hit.startOffset,0);assert.equal(hit.endOffset,n);
    note('find-'+step,{hit});
  };
  const dialog=async(enclose,n)=>{
    await target(n);
    if(enclose)await menu('拼音指南选项','带圈字符…');
    else await menu('中文版式选项','合并字符…');
    await d.observe(d.modal+' [name=action]');
    assert.equal(await d.node(d.modal+' [name=action]','n.value'),enclose?'enclose':'combine');
  };
  if(mixed){
    for(const [enclose,limit] of [[true,2],[false,6]]){
      for(const n of [limit+1,limit]){
        await dialog(enclose,n);
        const disabled=await d.node(d.modal+' button[type=submit]','n.disabled');
        assert.equal(disabled,n>limit);
        note('limit',{enclose,n,disabled});await c.shot(key+'-limit-'+n);
        await d.press('Escape','Escape',27);
        await c.until(()=>d.node(d.modal,'!n'),'close before next limit');
        assert.deepEqual(await read(),original);
      }
    }
  }
  const lines=parent=>d.node(parent+' [data-word-east-combine]',
    '({bracket:n.dataset.wordEastCombine,left:getComputedStyle(n,"::before").content,right:getComputedStyle(n,"::after").content,'+
    'rows:[...n.querySelectorAll(".word-east-combined-lines>span")].map(el=>el.textContent),'+
    'delta:n.querySelector(".word-east-combined-lines>span+span").getBoundingClientRect().top-n.querySelector(".word-east-combined-lines>span").getBoundingClientRect().top})');
  const enclosure=parent=>d.node(parent+' [data-word-enclosure]',
    '({symbol:n.dataset.wordEnclosure,base:n.textContent,points:Math.round(parseFloat(getComputedStyle(n).fontSize)*750)/1000})');
  if(mixed||mode==='enclose'){
    const ann=await action('enclose',async()=>{
      await dialog(true,1);
      await d.fill('symbol','◇');await d.fill('glyphSize',size);
      const preview=await enclosure(modal);note('enclose-preview',{preview});
      assert.deepEqual(preview,{symbol:'◇',base:base[0],points:size});
      await c.shot(key+'-enclosure');await d.submit();
    });
    assert.equal(ann.after.text,base);assert.equal(ann.after.runs[0].fontSize,size);
    assert.ok(ann.after.runs[0].fieldId);
    assert.deepEqual(await enclosure(selector),{symbol:'◇',base:base[0],points:size});
    await lookup('enclose',1);
    const plain=await action('uncover',async()=>{
      await dialog(true,1);await d.fill('action','uncover');await d.submit();
    });
    assert.equal(plain.after.text,base);assert.ok(!plain.after.runs[0].fieldId);
    assert.equal(plain.after.runs[0].fontSize,size);
    assert.equal(await d.node(selector+' [data-word-enclosure]','!n'),true);
    // Removing the field keeps the explicitly selected 13pt base glyph.
    // This is the single-line geometry that later restore actions must match.
    before=plain.paper;
    if(!mixed){
      const edited=await action('edit',async()=>{
        await target(1);await c.call('Input.insertText',{text:'南'});
      });
      assert.equal(edited.after.text,'南'+base.slice(1));
      const {cold}=await reopen();assert.equal(cold.text,edited.after.text);
      c.passed('UI-H008');return;
    }
  }
  if(mixed||mode==='combine'){
    const n=mixed?6:4;
    const applied=await action('combine',async()=>{
      await dialog(false,n);
      const preview=await lines(modal);note('combine-preview',{preview});
      assert.deepEqual(preview.rows,[base.slice(0,n/2),base.slice(n/2,n)]);
      assert.ok(preview.delta>2);
      await c.shot(key+'-combined-dialog');await d.submit();
    });
    const actual=await lines(selector);
    assert.deepEqual(actual.rows,[base.slice(0,n/2),base.slice(n/2,n)]);
    assert.ok(actual.delta>2);
    assert.ok(applied.paper.marks[n][1]-applied.paper.marks[0][1]<.8*(before.marks[n][1]-before.marks[0][1]));
    assert.equal(applied.after.text,base);
    assert.equal(applied.after.runs[0].eastAsianLayout.combine,true);
    if(mixed){
      const runs=applied.after.runs.filter(r=>r.startOffset<n);
      assert.ok(runs.length>=2);assert.equal(runs[0].fontSize,size);
      assert.ok(Number.isSafeInteger(runs[0].eastAsianLayout.id));
      assert.equal(new Set(runs.map(r=>r.eastAsianLayout.id)).size,1);
      const fontSizes=await d.node(selector+' .word-east-group','[...n.querySelectorAll(".word-run")].map(r=>parseFloat(getComputedStyle(r).fontSize))');
      assert.ok(Math.abs(fontSizes[0]-size*.53*4/3)<.01);
      assert.ok(Math.abs(fontSizes[1]-face.fontSize*.53*4/3)<.01);
      note('combined-sizes',{fontSizes});
    }
    await lookup('combine',n);
    const restored=await action('separate',async()=>{
      await dialog(false,n);await d.fill('action','restore');await d.submit();
    });
    assert.equal(restored.after.text,base);
    assert.equal(await d.node(selector+' [data-word-east-combine]','!n'),true);
    assert.deepEqual(restored.after.paragraphFormat,original.paragraphFormat);
    if(!mixed){
      const {cold,paper}=await reopen();
      for(const k of ['color','fontSize','bold','italic','styleId'])assert.equal(cold.runs[0][k],face[k]);
      assert.ok(Math.abs(paper.marks[n][1]-before.marks[n][1])<1);
      c.passed('UI-H044');return;
    }
  }
  const n=mixed?7:5,half=Math.ceil(n/2);
  const doubleDialog=async restore=>{
    await target(n);await menu('中文版式选项','双行合一…');
    const preview=panel+' .word-two-lines-preview';
    await d.observe(preview);
    if(restore){
      await d.change(panel+' [aria-label="操作"]','restore');
      assert.equal(await d.node(preview,'n.textContent'),base.slice(0,n));
      assert.equal(await d.node(preview+' [data-word-east-combine]','!n'),true);
    }else{
      for(const [name,left,right] of [['none','',''],['round','(',')'],['curly','{','}'],['angle','〈','〉'],['square','[',']']]){
        await d.change(panel+' [aria-label="括号样式"]',name);
        const item=await lines(preview);
        assert.deepEqual(item.rows,[base.slice(0,half),base.slice(half,n)]);
        assert.equal(item.left,JSON.stringify(left));assert.equal(item.right,JSON.stringify(right));
        assert.ok(item.delta>2);note('lines-preview',{item});
      }
    }
    await c.shot(key+'-double-'+(restore?'restore':'preview'));
    await d.click(panel+' button[type=submit]:enabled');
  };
  const grouped=await action('double',()=>doubleDialog(false));
  assert.equal(grouped.after.text,base);
  const actual=await lines(selector);note('paper-double',{actual});
  assert.equal(actual.bracket,'square');assert.ok(actual.delta>2);
  assert.deepEqual(actual.rows,[base.slice(0,half),base.slice(half,n)]);
  await lookup('double',n);
  await action('restore',()=>doubleDialog(true));
  const {cold,paper}=await reopen();assert.equal(cold.text,base);
  assert.deepEqual(cold.paragraphFormat,original.paragraphFormat);
  assert.ok(cold.runs.every(run=>!run.eastAsianLayout?.combine));
  assert.equal(paper.lines,before.lines);
  assert.equal(paper.marks.length,before.marks.length);
  for(const [j,mark] of paper.marks.entries()){
    assert.equal(mark[0],before.marks[j][0]);
    assert.ok(Math.abs(mark[1]-before.marks[j][1])<1);
    assert.ok(Math.abs((mark[2]-paper.top)-(before.marks[j][2]-before.top))<1);
    assert.equal(mark[4],before.marks[j][4]);
  }
  c.passed(mixed?'UI-T094':'UI-H045');
}

export const titleEnclose=c=>layout(c,'enclose');
export const titleCombine=c=>layout(c,'combine');
export const titleDouble=c=>layout(c,'double');
export const mixedEast=c=>layout(c,'mixed');

export async function mixedVertical(c){
  const {d,t,selector,note,read,select,action,reopen,measure,body,original}=await characters(c,'local-vertical',typography[0],1);
  const surroundings=async()=>({
    adjacent:await read(body.items[2].id),
    section:(await t.read({scope:'section',id:original.sectionId})).section,
    drawings:(await t.read({scope:'drawings'})).items.map(({id,textDirection,storyId})=>({id,textDirection,storyId})),
    direction:await d.node(selector,'getComputedStyle(n).writingMode'),
  });
  const baseline=await surroundings(),before=await measure();
  note('baseline',{baseline});
  const change=async label=>{
    assert.equal(await select(2,6),'竖排甲乙');await d.command(label);
  };
  const tall=await action('vertical',()=>change('竖排文字'));
  assert.equal(tall.after.text,original.text);
  assert.deepEqual(tall.after.runs.filter(x=>x.eastAsianLayout?.vertical).map(x=>x.text),['竖排甲乙']);
  assert.deepEqual(await surroundings(),baseline);
  const field=selector+' [data-word-east-vertical]';
  const geometry=await d.node(field,'({direction:getComputedStyle(n).writingMode,height:n.getBoundingClientRect().height,width:n.getBoundingClientRect().width})');
  note('vertical-box',{geometry});
  assert.equal(geometry.direction,'sideways-lr');assert.ok(geometry.height>geometry.width*2.5);
  const reset=await action('horizontal',()=>change('恢复横排'));
  assert.ok(reset.after.runs.every(x=>!x.eastAsianLayout?.vertical));
  assert.equal(await d.node(field,'!n'),true);
  const {cold,paper}=await reopen();assert.equal(cold.text,original.text);assert.deepEqual(await surroundings(),baseline);
  assert.ok(Math.abs(paper.marks[6][1]-before.marks[6][1])<1);
  c.passed('UI-T095');
}
