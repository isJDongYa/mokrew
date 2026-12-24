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
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';

export const verticalFiles=['docx-04-multilingual-formatting.docx'];
const pageSelector='.document-body .office-page[data-document-page]';
const lines=Array.from({length:90},(_,i)=>({id:'word:para:AC90'+String(i+1).padStart(4,'0'),text:'山谷水AiW '+String(i+1).padStart(3,'0')}));
const body=lines.map(({text,id},i)=>
  '<w:p w14:paraId="'+id.slice(-8)+'"><w:pPr>'+(i&&i%10===0?'<w:pageBreakBefore/>':'')+
  '<w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/></w:pPr>'+
  '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="PingFang SC"/><w:sz w:val="24"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>').join('');
const section='<w:sectPr><w:pgSz w:w="7800" w:h="10000" w:orient="portrait"/>'+
  '<w:pgMar w:top="600" w:left="600" w:bottom="600" w:right="600" w:header="240" w:footer="240" w:gutter="0"/>'+
  '<w:textDirection w:val="tbRl"/></w:sectPr>';

function drawing(selector) {
  const pages=[...document.querySelectorAll(selector)];
  const paragraphs=pages[0]?.querySelectorAll('p[data-paragraph]');
  if(!paragraphs||paragraphs.length<2)return;
  const p=paragraphs[0],other=paragraphs[1];
  const style=getComputedStyle(p),pa=p.getBoundingClientRect(),pb=other.getBoundingClientRect();
  const range=(offset)=>{
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    for(let node=walker.nextNode();node;node=walker.nextNode()){
      if(offset<node.length){
        const r=new Range();r.setStart(node,offset);r.setEnd(node,offset+1);
        const box=r.getBoundingClientRect();
        return {x:box.left-pa.left,y:box.top-pa.top,width:box.width,height:box.height};
      }
      offset-=node.length;
    }
  };
  return {mode:style.writingMode,orientation:style.textOrientation,count:pages.length,reason:pages[0].dataset.wordFullLayout,
    partial:pages[0].dataset.wordLaidOutBlocks,reflow:pages[0].dataset.wordReflow,
    width:pages[0].offsetWidth,height:pages[0].offsetHeight,
    delta:pb.left-pa.left,left:pa.left,right:pb.left,first:p.textContent,second:other.textContent,
    characters:[0,1,2,3,4,5].map(range)};
}

export async function checkVerticalTrial(ctx) {
  const {evaluate,until,shot,passed,ui}=ctx;
  const {test,d,start,capture,reopen}=sample(ctx,verticalFiles[0],'vertical-flow');
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+section+'</w:body>'));
  await evaluate(`(()=>{
    const history=window.verticalTrial=[];
    const observer=window.verticalTrialObserver=new MutationObserver(()=>{
      const pages=[...document.querySelectorAll(${JSON.stringify(pageSelector)})];
      if(!pages.length)return;
      const p=pages[0],entry={count:pages.length,reason:p.dataset.wordFullLayout,
        partial:p.dataset.wordLaidOutBlocks,reflow:p.dataset.wordReflow};
      if(JSON.stringify(history.at(-1))!==JSON.stringify(entry))history.push(entry);
    });
    observer.observe(document.body,{subtree:true,childList:true,attributes:true,
      attributeFilter:['data-word-full-layout','data-word-laid-out-blocks','data-word-reflow']});
  })()`);
  await start();
  const shape=()=>evaluate('('+drawing.toString()+')('+JSON.stringify(pageSelector)+')');
  const first=pageSelector+' p[data-paragraph="'+lines[0].id+'"]';
  const keyboard=async label=>{
    await d.clickGlyph(first,1);
    await evaluate(`(()=>{
      const line=${ui(first)};
      const text=document.createTreeWalker(line,NodeFilter.SHOW_TEXT).nextNode();
      getSelection().collapse(text,1);
    })()`);
    const position=async()=>{
      await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
      const caret=await d.cursor();
      const box=await evaluate(`(()=>{
        const s=getSelection();if(!s?.rangeCount)return;
        const r=s.getRangeAt(0).getBoundingClientRect();
        return {x:r.left,y:r.top};
      })()`);
      return {id:caret?.id,offset:caret?.offset,...box};
    };
    const before=await position();
    await d.press('ArrowDown','ArrowDown',40);
    const down=await position();
    await d.press('ArrowUp','ArrowUp',38);
    const up=await position();
    console.log('caret',label,JSON.stringify([before,down,up]));
    return [before,down,up];
  };
  const stage=async(label,changed)=>{
    const mode=changed?'vertical-lr':'vertical-rl';
    const current=await until(async()=>{
      const result=await shape();
      return result?.mode===mode&&result;
    },'publish vertical columns '+label);
    console.log('columns',label,JSON.stringify(current));
    const pages=await test.pages('vertical-'+label);
    const items=pages.flatMap(p=>p.items.map(item=>({id:item.paragraphId,text:item.text})));
    const layout=(await d.word()).sections[0].pageLayout;
    const caret=label==='cold'?undefined:await keyboard(label);
    const history=await evaluate('window.verticalTrial');
    await capture(label,{current,layout,caret,history,count:items.length,first:items[0],last:items.at(-1)});
    assert.equal(current.reason,'vertical');
    assert.equal(current.count,9);
    assert.ok(history.length>0&&history.every(row=>row.count===9&&row.reason==='vertical'&&!row.partial&&!row.reflow));
    assert.deepEqual(items,lines);
    assert.ok(pages.every((p,n)=>p.paginationComplete&&p.physical===n+1&&p.items.length===10&&p.pageCount===9));
    assert.deepEqual([layout.width,layout.height,layout.textDirection],changed?[500,390,'tbLrV']:[390,500,'tbRl']);
    assert.ok(changed?current.delta>0:current.delta<0);
    assert.equal(current.orientation,changed?'upright':'sideways');
    assert.ok(Math.abs(current.width-layout.width*4/3)<2&&Math.abs(current.height-layout.height*4/3)<2);
    const [first,second,,,thin,wide]=current.characters;
    assert.ok(second.y>first.y&&Math.abs(second.x-first.x)<1);
    assert.ok(changed?Math.abs(thin.height-wide.height)<1:thin.height*2<wide.height);
    assert.equal(current.first,lines[0].text);assert.equal(current.second,lines[1].text);
    if(caret){
      assert.deepEqual(caret.map(p=>p.id),Array(3).fill(lines[0].id));
      assert.deepEqual(caret.map(p=>p.offset),[1,2,1]);
      assert.ok(caret[1].y>caret[0].y&&Math.abs(caret[2].y-caret[0].y)<1);
    }
    return current;
  };
  const before=await stage('initial',false);
  await shot('vertical-before');
  // A horizontal edit can enter incremental layout. Undo must drop that state and restart at block zero.
  const transitions=[];
  const switched=async(label,vertical)=>{
    const current=await until(async()=>{
      const view=await shape();
      return (vertical?view?.mode==='vertical-rl'&&view.reason==='vertical':view?.mode==='horizontal-tb'&&view.reflow)&&view;
    },'switch the pagination policy '+label);
    const pages=await test.pages('switch-'+label);
    const items=pages.flatMap(p=>p.items.map(row=>({id:row.paragraphId,text:row.text})));
    assert.deepEqual(items,lines);
    const {revision,cursor}=await d.status();
    const history=await evaluate('window.verticalTrial.splice(0)');
    transitions.push({label,revision,cursor,current,history,first:items[0],last:items.at(-1),count:items.length});
    test.report('vertical-switch',transitions);
    console.log('layout',label,current.reason,current.reflow);
    assert.equal(current.count,9);
    assert.equal(current.partial,undefined);
    if(vertical){
      assert.equal(current.reflow,undefined);
      assert.deepEqual(current.characters,before.characters);
      assert.ok(history.length&&history.every(frame=>frame.count===9&&frame.reason==='vertical'&&!frame.partial&&!frame.reflow));
    }else{
      assert.equal(current.reason,undefined);
      assert.ok(JSON.parse(current.reflow));
    }
  };
  await evaluate('window.verticalTrial.splice(0)');
  await test.edit({kind:'word.setSectionLayout',sectionId:'word:section:0',textDirection:'lrTb'});
  await switched('horizontal',false);
  await shot('horizontal-reference');
  await d.history('撤销');
  await switched('vertical',true);
  await d.history('重做');
  await switched('horizontal-redo',false);
  await d.history('撤销');
  await switched('vertical-again',true);
  await shot('vertical-restart');
  await test.edit({kind:'word.setSectionLayout',sectionId:'word:section:0',textDirection:'tbLrV',pageWidth:500,
    pageHeight:390,orientation:'landscape'});
  const changed=await stage('direction',true);
  await shot('vertical-changed');
  await d.history('撤销');
  const undone=await stage('undo',false);
  await d.history('重做');
  const redone=await stage('redo',true);
  const xml=await reopen();
  const cold=await stage('cold',true);
  await shot('vertical-reopened');
  await evaluate('window.verticalTrialObserver.disconnect()');
  assert.match(xml,/<w:textDirection w:val="tbLrV"/u);
  assert.ok(xml.includes('w:orient="landscape"'));
  assert.deepEqual(undone.characters,before.characters);
  assert.deepEqual(redone.characters,changed.characters);
  assert.deepEqual(cold.characters,changed.characters);
  passed('DOCX-07-ST-10','DOCX-07-OUT-08');
}
