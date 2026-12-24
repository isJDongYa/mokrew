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
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync,readdirSync,mkdirSync } from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,loadImage} from '@napi-rs/canvas';

const title='pptx-17-master-layout-design.pptx';
export const pptxMathGeometryFixtures=[title];
export const checkPptxStrictMathGeometry=context=>run(context,'strict');
export const checkPptxTransitionalMathGeometry=context=>run(context,'transitional');
export const checkPptxInlineMathGeometry=context=>run(context,'inline');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
function bounds(points) {
  const x=points.map(p=>p.x),y=points.map(p=>p.y);
  const left=Math.min(...x),top=Math.min(...y),right=Math.max(...x),bottom=Math.max(...y);
  return {left,right,top,bottom,width:right-left,height:bottom-top,middle:(left+right)/2};
}
async function run(context,channel){
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,hit,resize,project,savedChecklistSamples,
    ui,waitForForm,call,activeDocument,host,tree}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const inline=channel==='inline';
  const file=inline?title:'regressions/xsd-office-math/pptx-'+channel+'-native-office-math-declarations.pptx';
  const path=join(project,title);
  const bytes=inline?readFileSync(path):readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/pptx',file));
  const source=open(path,bytes);
  const shapeId=inline?'2':'81';
  const observations={channel,file,original:sha(bytes)};
  const layout=(session,id)=>session.preview({view:'pptx-agent-ast',selector:{scope:'layout',page:1,shapeId:id}}).pptx.boxes.items[0];
  const math=(session,id)=>{
    const model=layout(session,id);
    assert.equal(model.lines.length,1);
    assert.deepEqual(model.limitations,[]);
    const [eq]=model.lines[0].equations;
    const paragraph=session.ast().presentation.slides[0].elements.find(item=>item.id===id).textBody.paragraphs[0];
    const spacing={before:paragraph.spaceBefore,after:paragraph.spaceAfter,line:paragraph.lineSpacing};
    if(inline){
      if(observations.spacing)assert.deepEqual(spacing,observations.spacing);
      else observations.spacing=spacing;
    }
    assert.ok(eq?.glyphs.length>0);
    if(inline)assert.equal(eq.baseline[0].y,model.lines[0].baseline[0].y);
    const glyphs=eq.glyphs.map(item=>({role:item.role,...bounds(item.polygon)}));
    return {start:eq.start,end:eq.end,baseline:eq.baseline,glyphs,rules:eq.rules.map(item=>({kind:item.kind,...bounds(item.polygon)}))};
  };
  const matrix=()=>{
    const data=math(source,'81');
    const [left,...body]=data.glyphs;
    const right=body.pop();
    assert.equal(left.role,'left');
    assert.equal(right.role,'right');
    assert.equal(left.height,right.height);
    for(const cell of body.filter(c=>c.width>0)){
      assert.ok(left.top<=cell.top&&left.bottom>=cell.bottom);
      assert.ok(cell.left>left.right&&cell.right<right.left);
    }
    return data;
  };
  try{
    const slideId=source.ast().presentation.slides[0].id;
    if(inline){
      source.apply({kind:'presentation.insertMath',slideId,shapeId,range:{start:7,end:7},text:'\\sqrt(y)/8'});
      const first=math(source,shapeId);
      assert.deepEqual([first.start,first.end],[7,15]);
      assert.deepEqual(first.rules.map(r=>r.kind),['radical','fraction']);
      assert.ok(first.rules[0].top<first.rules[1].top);
      observations.originalEquation=first;
    }else{
      const before=matrix();
      const limits=math(source,'82');
      const [op,upper,lower]=limits.glyphs;
      assert.deepEqual([op.role,upper.role,lower.role],['operator','upper','lower']);
      assert.ok(upper.bottom<op.top&&lower.top>op.bottom);
      assert.ok(Math.abs(upper.middle-op.middle)<2&&Math.abs(lower.middle-op.middle)<2);
      assert.equal(limits.rules[0].kind,'bar');
      observations.operator=limits;
      observations.originalEquation=before;
      const target={kind:'presentation.setMathSlot',slideId,shapeId,paragraph:0,equation:0};
      for(const [suffix,expected,text] of [['1.0','1','12/5'],['2.0','3','3/6'],['1.1','2','x^2'],['2.1.0.0','4','']]){
        const command={...target,address:'0.1.0.'+suffix,expected,text};
        const old=source.ast().presentation.slides[0];
        source.apply(command);
        assert.ok(source.undo());
        assert.deepEqual(source.ast().presentation.slides[0],old);
        assert.ok(source.redo());
      }
      const changed=matrix();
      const [a,b]=changed.rules;
      assert.ok(changed.glyphs[0].height>before.glyphs[0].height);
      assert.ok(Math.abs(a.middle-b.middle)<2);
      assert.ok(a.width>b.width);
      assert.ok(changed.glyphs[4].top<changed.glyphs[3].top);
      observations.changedMatrix=changed;
    }
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  await resize(1660,1020);
  const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const mathNode=id=>page+' [data-slide-text-object="slide:'+id+'"] math[data-slide-math]';
  await openOffice(title,page);
  const read=async scope=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'pptx-agent-ast',selector:{scope,page:1,shapeId,paragraph:0,equation:0,address:inline?'0.1':'0.1.0.1.0.0.1'}})).content.pptx;
  const measure=()=>evaluate(`(()=>{
    const page=${ui(page)},box=page.getBoundingClientRect(),primary=${ui(mathNode(shapeId))};
    if(!primary)return;
    const position=element=>{
      const rect=element.getBoundingClientRect();
      return {x:(rect.x-box.x)/box.width,y:(rect.y-box.y)/box.height,w:rect.width/box.width,h:rect.height/box.height};
    };
    const q=(node,selector)=>[...node.querySelectorAll(selector)].map(position);
    const operator=${ui(mathNode('82'))};
    return {members:q(primary,'mfrac'),cells:q(primary,'mtd'),powers:q(primary,'msup'),fences:q(primary,'mo'),
      matrix:q(primary,'mtable'),radical:q(primary,'msqrt'),op:operator?q(operator,'munderover > *'):[],
      top:position(primary),outer:position(primary.closest('.slide-text-paragraph')),
      neighbors:[...primary.closest('.slide-text-paragraph').children].filter(el=>!el.contains(primary))
        .map(el=>({text:el.textContent,...position(el)}))};
  })()`);
  await hit('enable formula selection','button.document-mode[aria-label="编辑"]');
  const before=await until(measure,'measure formula');
  observations.screen=before;
  if(inline) {
    assert.equal(before.radical.length,1);
    assert.equal(before.members.length,1);
  }else{
    assert.equal(before.powers.length,1);
    assert.equal(before.cells.length,4);
    assert.equal(before.op.length,3);
    assert.ok(before.op[1].y>before.op[0].y&&before.op[2].y<before.op[0].y);
    assert.ok(before.fences[0].h>=before.matrix[0].h*.97);
    assert.equal(before.members.length,2);
  }
  const address=inline?'0.1':'0.1.0.1.0.0.1';
  const expected=inline?'8':'5';
  const selector=mathNode(shapeId)+' [data-word-math-slot="'+address+'"]';
  await until(()=>evaluate('Boolean('+ui(selector)+')'),'locate denominator '+address);
  assert.equal((await read('math')).node.expected,expected);
  await evaluate(ui(selector)+'.focus()');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  const input='.form-popover [aria-label="公式项内容"]';
  await until(()=>evaluate('Boolean('+ui(input)+')'),'enter denominator');
  assert.equal(await evaluate(ui(input)+'.value'),expected);
  await evaluate(ui(input)+'.value="12345";'+ui(input)+'.closest("form").requestSubmit()');
  await waitForForm();
  const value=async target=>until(async()=>(await read('math')).node.expected===target,'read edited '+target);
  await value('12345');
  const quick=name=>'.office-quick-actions button[aria-label="'+name+'"]:not(:disabled)';
  await hit('undo formula',quick('撤销'));await value(expected);
  await hit('redo formula',quick('重做'));await value('12345');
  await saveDocument();
  await reopenSavedOffice(title,page);
  await value('12345');
  if(await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')'))
    await hit('return to ribbon','button.document-mode[aria-label="编辑"]');
  observations.reopened=await measure();
  const live=observations.reopened;
  assert.ok(live.members[0].w>before.members[0].w);
  if(inline){
    const [first,last]=live.neighbors;
    assert.deepEqual(live.neighbors.map(row=>row.text),['Arrival',' checks']);
    assert.ok(first.x+first.w<=live.top.x+.001&&last.x>=live.top.x+live.top.w-.001);
    assert.ok(Math.abs(first.y-last.y)<.0001);
    const offset=(r)=>r.outer.y+r.outer.h/2;
    assert.ok(Math.abs(offset(live)-offset(before))<.0001,JSON.stringify({live,before}));
  }
  await shot('math-'+channel);
  const output=join(savedChecklistSamples??project,'rendered');
  mkdirSync(output,{recursive:true});
  await hit('tools','.document-ribbon:not([hidden]) [role=tab][aria-label="工具"]');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:output});
  let png;
  try{
    await hit('export PNG','.document-ribbon:not([hidden]) button[aria-label="导出当前幻灯片图像"]');
    png=await until(()=>readdirSync(output).find(file=>file.endsWith('.png')),'download slide');
  }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
  const final=readFileSync(path);
  const cold=open(path,final);
  try{
    const selected=math(cold,shapeId);
    const preview=cold.preview({view:'pptx-agent-page',selector:{page:1,width:1600}});
    assert.ok(!preview.metadata.limitations.some(row=>row.includes('math-approximation')));
    const {width,height}=cold.ast().presentation.slideSize;
    const rectangles=selected.glyphs.filter(item=>item.width>0).map(g=>({x:g.left/width,y:g.top/height,w:g.width/width,h:g.height/height}));
    const inspect=async(bytes,regions)=>{
      const image=await loadImage(bytes),ctx=createCanvas(image.width,image.height).getContext('2d');
      ctx.drawImage(image,0,0);
      const hits=regions.map(({x,y,w,h})=>{
        const pixels=ctx.getImageData(Math.floor(x*image.width),Math.floor(y*image.height),Math.ceil(w*image.width),Math.ceil(h*image.height)).data;
        let count=0;
        for(let i=0;i<pixels.length;i+=4)if(pixels[i+3]>127&&pixels[i]+pixels[i+1]+pixels[i+2]<545)count++;
        return count;
      });
      assert.ok(hits.every(value=>value>0),JSON.stringify({channel,hits,regions}).slice(0,360));
      return {width:image.width,height:image.height,hits,sha:sha(bytes)};
    };
    observations.saved=sha(final);
    observations.layout=selected;
    observations.preview=await inspect(preview.bytes,rectangles);
    observations.export=await inspect(readFileSync(join(output,png)),[...live.members,...live.op,...live.fences,...live.radical]);
    const schema=await cold.validateSchema({part:cold.ast().presentation.slides[0].partPath});
    assert.equal(schema.issueCount,0,JSON.stringify(schema.issues).slice(0,490));
    if(savedChecklistSamples){
      writeFileSync(join(savedChecklistSamples,'math-'+channel+'.pptx'),final);
      writeFileSync(join(savedChecklistSamples,'math-'+channel+'.json'),JSON.stringify(observations,null,2)+'\n');
      writeFileSync(join(savedChecklistSamples,'math-'+channel+'.png'),preview.bytes);
    }
  }finally{cold.close()}
  passed('PPTX formula geometry '+channel);
}
