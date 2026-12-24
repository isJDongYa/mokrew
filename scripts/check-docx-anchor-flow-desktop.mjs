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
// Keep the picture, blip and part relationship from D035. Rewrite only a disposable
// copy and compare the live drawing AST, the published layout and DOM glyph ranges.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync} from 'fflate';
import {buttons,item} from './check-docx-table-surface-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {floatFixtures,probe} from './check-docx-page-geometry-desktop.mjs';

export const wrapFixtures=floatFixtures,mirrorFixtures=floatFixtures;
const pid='word:para:62500003';
const update=options=>({kind:'word.setImageProperties',drawingId:'1',...options});
const para=(n,body)=>'<w:p w14:paraId="6250000'+n+'"><w:pPr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/></w:pPr>'+body+'</w:p>';
const run=text=>'<w:r><w:t>'+text+'</w:t></w:r>';
const pageSize=648;
const near=(left,right,what,epsilon=.35)=>assert.ok(Math.abs(left-right)<epsilon,what+' '+left+' expected '+right);
const round=n=>Math.round(n*100)/100;
const px=pt=>pt*4/3;
const text='水位标记与仪表记录'.repeat(46);
function start(test,mirror,anchor){
  test.prepare((xml,parts)=>{
    let drawing=xml.match(/<w:drawing>.*?<\/w:drawing>/su)[0];
    if(anchor){
      // Apply the D035 outline to the D008 picture, retaining its own
      // relationship, description and local graphic namespaces.
      const contents=drawing.slice(drawing.indexOf('<wp:docPr'),drawing.indexOf('</wp:inline>'));
      drawing='<w:drawing>'+anchor.replace('<wp:anchor ','<wp:anchor xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ')+
        contents.replace('cx="5532120" cy="2285006"','cx="2336800" cy="1730963"')+'</wp:anchor></w:drawing>';
    }
    if(mirror){
      const settings='word/settings.xml';
      parts[settings]=strToU8(strFromU8(parts[settings]).replace('<w:proofState','<w:mirrorMargins/><w:proofState'));
      drawing=drawing.replace(/<wp:wrapTight.*?<\/wp:wrapTight>/su,'<wp:wrapNone/>')
        .replaceAll(/cx="\d+" cy="\d+"/gu,'cx="342900" cy="254000"');
    }else{
      // Retain the notch and shorten the left edge to distinguish tight from square.
      drawing=drawing.replace('<wp:start x="0"','<wp:start x="2160"')
        .replace('<wp:lineTo x="0" y="0"/>','<wp:lineTo x="0" y="15390"/><wp:lineTo x="2160" y="15390"/><wp:lineTo x="2160" y="0"/>')
        .replace('distR="50800"','distR="76200"').replace('distL="50800"','distL="266700"')
        .replace(/<wp:positionV.*?<\/wp:positionV>/su,'<wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>');
    }
    const contents=para(1,run('Gantry clearance'))+(mirror?para(2,run('Column one')+'<w:r><w:br w:type="column"/></w:r>'):'')
      +para(3,(mirror?run('ABC'): '')+'<w:r>'+drawing+'</w:r>'+run(mirror?'DE':text))
      +'<w:sectPr><w:pgSz w:w="'+pageSize*20+'" w:h="14400"/><w:pgMar w:top="720" w:left="1440" w:right="720" w:bottom="720" w:header="240" w:footer="240" w:gutter="0"/>'
      +(mirror?'<w:cols w:num="2" w:space="480"/>':'')+'</w:sectPr>';
    return xml.replace(/<w:body>.*?<\/w:body>/su,'<w:body>'+contents+'</w:body>');
  });
}
function rendered(){
  const frame=document.querySelector('.document-body .word-floating-layer [data-word-picture="1"]');
  const page=frame?.closest('.office-page');
  if(!page)return;
  const origin=page.querySelector('[data-word-floating-origin="1"]'), p=origin?.closest('[data-paragraph]');
  if(!p)return;
  const paper=page.getBoundingClientRect(),box=frame.getBoundingClientRect(),scale=paper.width/864;
  const x=n=>Math.round((n-paper.left)/scale*100)/100,y=n=>Math.round((n-paper.top)/scale*100)/100;
  const rows=[...p.querySelectorAll('.word-wrap-line')].map(line=>{
    const r=line.getBoundingClientRect();
    return {top:y(r.top),bottom:y(r.bottom),strips:[...line.querySelectorAll('.word-wrap-interval')].map(s=>{
      const b=s.getBoundingClientRect(),range=document.createRange();
      range.selectNodeContents(s);
      const rects=[...range.getClientRects()].filter(r=>r.width>0);
      return {left:x(b.left),right:x(b.right),glyphStart:x(Math.min(...rects.map(r=>r.left))),glyphEnd:x(Math.max(...rects.map(r=>r.right)))};
    })};
  });
  return {page:Number(page.dataset.documentPage),id:frame.dataset.wordFloatingAnchor,wrap:frame.dataset.wordWrap,
    left:x(box.left),right:x(box.right),top:y(box.top),bottom:y(box.bottom),char:x(origin.getBoundingClientRect().left),
    column:x((p.closest('.word-column')??p).getBoundingClientRect().left),rows,text:p.textContent};
}
async function show(context,label){
  await context.evaluate("document.querySelector('.document-body .word-floating-layer [data-word-picture=\"1\"]').scrollIntoView({block:'center',behavior:'instant'})");
  await context.shot(label);
}
function observe(context,test){
  return async (label,expected)=>{
    const anchor=(await test.read({scope:'drawings',id:'1'})).item.anchor;
    if(label.startsWith('page-break')){
      const page=label.endsWith('undo')?1:2;
      await context.until(async()=>await context.evaluate("document.querySelectorAll('.document-body .office-page[data-document-page]').length")===(page),'physical pages '+page);
    }
    const pages=await test.pages('layout-'+label);
    const frames=pages.flatMap((page,i)=>page.metrics.objects.map(o=>({...o,page:i+1})));
    assert.equal(frames.length,1);
    const [frame]=frames;
    const paper=await context.until(async()=>{
      const state=await context.evaluate('('+rendered.toString()+')()');
      if(state?.page===frame.page&&state.wrap===frame.wrap&&Math.abs(state.left-frame.x)<1.5)return state;
    },'paper and layout agree '+label);
    test.report(label,{anchor,frame,paper});
    assert.equal(frame.anchorParagraph,pid);
    assert.equal(paper.id,pid);
    assert.equal(frame.id,'1');
    assert.equal(frame.wrap,anchor.wrap);
    near(paper.right-paper.left,frame.width,'frame width');
    near(paper.bottom-paper.top,frame.height,'frame height');
    const result={anchor,frame,paper};
    if(expected)assert.deepEqual(result,expected);
    return result;
  };
}
export const notchFixtures=['docx-01-operations-handbook.docx',...floatFixtures];
export function checkThroughMenu(context){
  const sample=unzipSync(readFileSync(join(context.project,floatFixtures[0])));
  const anchor=strFromU8(sample['word/document.xml']).match(/<wp:anchor [\s\S]*?<\/wp:wrapTight>/u)[0];
  return checkWrapFlow(context,anchor);
}
export async function checkWrapFlow(context,anchorSource){
  const test=probe(context,anchorSource?notchFixtures[0]:floatFixtures[0]),read=observe(context,test);
  start(test,false,anchorSource);
  await test.open();
  const initial=await read('initial');
  const outline=initial.anchor.polygon.points;
  assert.equal(outline.length,11);
  const results={};
  let before=initial;
  for(const wrap of ['square','tight','through','top-bottom']){
    if(anchorSource){
      const d=localDocxDriver(context);
      const frame='.document-body .word-floating-layer [data-word-picture="1"]';
      const name={square:'四周型',tight:'紧密型',through:'穿越型','top-bottom':'上下型'}[wrap];
      await context.mouseClick(frame);
      await d.observe(frame+'[data-selected]');
      await context.mouseClick(frame+' '+buttons('布局选项'));
      await d.observe(item(name));
      await context.shot('menu-'+wrap);
      await context.mouseClick(item(name));
      await context.until(()=>context.evaluate('document.querySelector('+JSON.stringify(frame)+')?.dataset.wordWrap==='+JSON.stringify(wrap)),'applied menu '+wrap);
    }else await test.edit(update({wrap}));
    const state=await read(wrap),{anchor,frame,paper}=state;
    assert.equal(anchor.wrap,wrap);
    assert.deepEqual(anchor.distances,{left:21,right:6,top:2,bottom:2});
    if(wrap==='tight'||wrap==='through')assert.deepEqual(anchor.polygon.points,outline);
    assert.equal(paper.text,text);
    near(frame.x,px(72+(pageSize-108-184)/2),'center');
    near(frame.y,px(72),'float top');
    const rows=paper.rows.filter(row=>row.top>=frame.y&&row.bottom<=frame.y+frame.height*.7);
    assert.ok(rows.length>=3,'enough rows through notch');
    const left=px(72),right=px(pageSize-36);
    const edges=wrap==='top-bottom'?[]:[[left,frame.x+(wrap==='square'?0:.1*frame.width)-px(21)],
      ...(wrap==='through'?[[frame.x+frame.width*6300/21600+px(6),frame.x+frame.width*15300/21600-px(21)]]:[]),
      [frame.x+frame.width+px(6),right]];
    for(const row of rows){
      assert.equal(row.strips.length,edges.length);
      if(row.strips.length)assert.ok(row.strips[0].glyphEnd<frame.x);
      row.strips.forEach((s,i)=>{
        near(s.left,edges[i][0],'strip left');near(s.right,edges[i][1],'strip right');
        assert.ok(s.glyphStart>=s.left-.2&&s.glyphEnd<=s.right+.2&&s.glyphStart<s.glyphEnd);
      });
    }
    const below=paper.rows.find(row=>row.top>=frame.y+frame.height+px(2));
    assert.equal(below.strips.length,1);
    near(below.strips[0].left,left,'full left');near(below.strips[0].right,right,'full right');
    results[wrap]={anchorId:frame.anchorParagraph,rows:rows.length,intervals:rows[0].strips,width:round(rows[0].strips.reduce((n,s)=>n+s.right-s.left,0))};
    await context.shot('fl-23-'+wrap);
    await test.history('撤销');await read(wrap+'-undo',before);
    await test.history('重做');await read(wrap+'-redo',state);
    before=state;
  }
  assert.ok(results.through.width>results.tight.width&&results.tight.width>results.square.width);
  // Also exercise a non-default side through a mode which cannot express it.
  for(const [i,patch] of [{wrap:'through',wrapSide:'left'},{wrap:'top-bottom'},{wrap:'through'}].entries()){
    await test.edit(update(patch));
    const state=await read('restore-'+i);
    if(patch.wrap==='through'){
      assert.equal(state.anchor.side,'left');
      assert.deepEqual(state.anchor.polygon.points,outline);
      const occupied=state.paper.rows.filter(row=>row.top>=state.frame.y&&row.bottom<=state.frame.y+state.frame.height*.7);
      assert.ok(occupied.length>=3&&occupied.every(r=>r.strips.length===1&&r.strips[0].right<state.frame.x+.1*state.frame.width));
    }
    await test.history('撤销');await read('restore-'+i+'-undo',before);
    await test.history('重做');await read('restore-'+i+'-redo',state);
    before=state;
  }
  await test.reopen();await read('reopened',before);
  test.report('wrap-results',results);
  context.passed(anchorSource?'UI-O137':'FL-23');
}
export async function checkMirrorFlow(context){
  const test=probe(context,floatFixtures[0]),read=observe(context,test);
  start(test,true);
  await test.open();
  let before=await read('initial');
  const results=[];
  async function apply(label,command){
    await test.edit(command);
    const state=await read(label);
    await test.history('撤销');await read(label+'-undo',before);
    await test.history('重做');await read(label+'-redo',state);
    before=state;
    return state;
  }
  for(const page of [1,2]){
    const odd=page===1;
    if(!odd)await apply('page-break',{kind:'word.setParagraphFormat',paragraphId:'word:para:62500002',paragraphFormat:{pageBreakBefore:true}});
    const margin=px(odd?72:36),right=px(pageSize-(odd?36:72)),column=margin+px((pageSize-108+24)/2);
    const origins={page:0,margin,column,character:before.paper.char,insideMargin:odd?0:right,outsideMargin:odd?right:0};
    for(const [reference,origin] of Object.entries(origins)){
      for(const offset of (['margin','column','character'].includes(reference)?[-3,6]:[6])){
        const label=page+'-'+reference+(offset<0?'-negative':'-positive');
        const {anchor,frame,paper}=await apply(label,update({horizontalRelativeFrom:reference,horizontalOffset:offset}));
        assert.equal(frame.page,page);assert.equal(frame.horizontal,reference);
        assert.deepEqual(anchor.horizontal,{relativeFrom:reference,offset});
        assert.equal(paper.text,'ABCDE');
        near(column,paper.column,'2nd column');
        assert.ok(paper.char>column+12);
        near(frame.x,origin+px(offset),'x '+label);
        results.push({label,origin,offset,x:frame.x,column:paper.column,char:paper.char,left:paper.left});
        if(reference==='character'&&offset===6)await show(context,'fl-25-'+label);
      }
    }
    for(const align of ['inside','outside']){
      const label=page+'-'+align;
      const {anchor,frame,paper}=await apply(label,update({horizontalRelativeFrom:'margin',horizontalAlignment:align}));
      assert.deepEqual(anchor.horizontal,{relativeFrom:'margin',align});
      assert.equal(frame.page,page);
      near(frame.x,(align==='inside')===odd?margin:right-frame.width,'align '+label);
      results.push({label,margin,right,x:frame.x,width:frame.width,left:paper.left});
      await show(context,'fl-25-'+label);
    }
  }
  await test.reopen();await read('reopened',before);
  test.report('mirror-results',results);
  context.passed('FL-25');
}
