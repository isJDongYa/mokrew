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
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import { pictures } from './check-docx-picture-alignment-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { buttons,ribbon,tab,para,q } from './check-docx-table-surface-desktop.mjs';

import {checkDocxPaperConnector} from './check-docx-visual-desktop.mjs';
const files={
  35:['docx-24-gantry-clearance-anchors.docx','bd0262fa9ac9'],
  69:['docx-45-pressure-trends-during-drawdown.docx','7979e6e6903c'],
  88:['docx-55-canal-operation-smartart.docx','47e00f93372f'],
  117:['docx-75-locked-canvas-strict.docx','878d53aece09'],
  133:['docx-86-empty-paper.docx','a4bedf390d7d'],
  138:['docx-92-basin-shape-guides.docx','84b2852c8046'],
  140:['docx-94-canal-shift-smartart-hierarchy.docx','a49c12be6ebe'],
  145:['docx-97-basin-native-groups.docx','670e30226c96'],
  146:['docx-98-pumping-station-wordart.docx','7c5f4966f4b8'],
  153:['mokrew-docx-visual-native-connector-20261210-01.docx','f12ca4428346'],
};
export const routingFiles=Object.values(files).map(([name])=>name);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const page='.document-body .office-page';
const graphic=(w,id)=>w.blocks.find(b=>b.drawingId===String(id))??w.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId===String(id))?.image;
const signature=w=>sha(JSON.stringify(w.blocks.map(b=>[b.type,b.text,b.drawingId,b.anchor,b.width,b.height,b.chart,b.diagram,b.geometryDetail])));
const close=(a,b,t=1)=>assert.ok(Math.abs(a-b)<t,'expected '+a+' ≈ '+b+' ± '+t);
const xml=(saved,part='word/document.xml')=>new TextDecoder().decode(saved[part]);
const diff=(zip,saved)=>Object.keys({...zip,...saved}).filter(k=>!k.endsWith('/')&&(!zip[k]||!saved[k]||sha(zip[k])!==sha(saved[k]))).sort();
const readNode=(c,s,fn,...args)=>c.evaluate('('+fn+')('+q(s)+(args.length?','+args.map(arg=>JSON.stringify(arg)).join(','):'')+')');
const rect=(c,s)=>readNode(c,s,n=>{const b=n.getBoundingClientRect();return {x:b.x,y:b.y,w:b.width,h:b.height}});
async function open(context,id){
  // Hidden Electron can stall animation frames when the host display sleeps.
  // Bound only the idle delays. Explicit visibility, geometry and AST checks
  // still determine whether each operation passes.
  const evaluateIdle=expr=>context.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])' : expr);
  const d=pictures({...context,evaluate:evaluateIdle}),[name,digest]=files[id];
  const {project,shot,call,evaluate,until,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=context;
  const path=join(project,name),source=readFileSync(path),initialHash=sha(source),zip=unzipSync(source);
  assert.ok(initialHash.startsWith(digest));
  await installMemoryClipboard(context);
  await context.resize(1760,980);await d.scenario(name);
  const original=await d.word(),records=[];
  const note=(step,extra={})=>{records.push({step,...extra});d.record('object-routing',null,{name,id,initialHash,records})};
  const key=async(k,modifiers=0)=>{await d.press(k,k,{Escape:27,Enter:13,ArrowUp:38,ArrowDown:40,ArrowLeft:37,ArrowRight:39,Backspace:8,Delete:46}[k],modifiers);await d.idle()};
  const show=async s=>{await d.observe(s);await d.node(s,'n.scrollIntoView({block:"center",inline:"center",behavior:"instant"})');await d.idle()};
  const has=s=>evaluate('!!'+q(s));
  const gone=s=>until(async()=>!await has(s),'no stale '+s);
  const pointer=async(type,p,button='left',buttons=0)=>call('Input.dispatchMouseEvent',{type,...p,button,buttons,clickCount:1});

  const tap=async(p,modifiers=0,button='left')=>{
    await pointer('mousePressed',{...p,modifiers},button,button==='left'?1:2);
    await pointer('mouseReleased',{...p,modifiers},button);await d.idle();
  };
  const edit=async()=>{const edit='button.document-mode[aria-label="编辑"]';if(await has(edit))await d.click(edit);await d.observe('.document-body[data-word-paper-editor]')};
  const save=async(tag,sel,projector,expectedParts)=>{
    const before=await d.word();await saveDocument();
    const bytes=readFileSync(path),saved=unzipSync(bytes),changed=diff(zip,saved);
    if(out)writeFileSync(join(out,'saved-'+tag+'.docx'),bytes);
    note(tag+'-save',{changed,sha:sha(bytes)});
    if(expectedParts)assert.deepEqual(changed,expectedParts.toSorted());
    await reopenSavedOffice(name,page);await d.idle();await edit();await show(sel);
    const after=await d.word(),post=projector(after);
    assert.deepEqual(post,projector(before));note(tag+'-cold',{projection:post});
    await shot(tag+'-cold');return saved;
  };
  const stable=async()=>{
    assert.equal((await d.status()).cursor,0);assert.equal(signature(await d.word()),signature(original));assert.equal(sha(readFileSync(path)),initialHash);
    note('unchanged',{projection:signature(original)});
  };
  note('open',{projection:signature(original)});
  return {...d,context,shot,pointer,show,has,gone,key,original,note,save,stable,tap,zip,name,path};
}
export async function checkJoin(c){
  const [name,digest]=files[153],path=join(c.project,name),initialHash=sha(readFileSync(path));assert.ok(initialHash.startsWith(digest));
  await installMemoryClipboard(c);
  let count=0;
  await checkDocxPaperConnector({...c,shot:tag=>c.shot('j059-'+tag.replace(/^docx-/u,'')+(tag.includes('offers')?'-'+(++count):''))});
  const result=c.savedChecklistSamples;
  if(result){
    writeFileSync(join(result,'saved-j059.docx'),readFileSync(path));
    const baseline=JSON.parse(readFileSync(join(result,'paper-connector.json'),'utf8'));
    writeFileSync(join(result,'object-routing.json'),JSON.stringify({name,id:153,initialHash,records:[baseline]},null,2));
  }
  c.passed('UI-J059');
}

const shape=id=>page+' [data-word-native-shape="'+id+'"]';
async function inspectHit(c,d,id,solid,tag){
  const frame=shape(id),path=frame+' svg path';await d.show(frame);await d.observe(path);
  const hit=await readNode(c,path,(p,solid)=>{
    const frame=p.closest('[data-word-native-shape]'),b=frame.getBoundingClientRect(),m=p.getScreenCTM(),inverse=m.inverse();
    const toPoint=p=>({x:p.x,y:p.y});
    const list={rotation:frame.style.transform,fill:getComputedStyle(p).fill,b:b.toJSON()};
    for(let y=b.top+5;y<b.bottom-4;y+=3)for(let x=b.left+5;x<b.right-4;x+=3){
      const t=new DOMPoint(x,y),local=t.matrixTransform(inverse),under=document.elementFromPoint(x,y);
      if(!under?.closest('.office-page'))continue;
      if(solid&&p.isPointInFill(local)&&under.closest('[data-word-native-shape]')===frame)list.painted??=toPoint(t);
      if(p.isPointInFill(local)||p.isPointInStroke(local)||under.closest('button,[data-word-native-shape],[data-word-picture]'))continue;
      list.empty??=toPoint(t);
      const block=under.closest('[data-paragraph]');
      if(block&&block.textContent.trim()&&!list.below)list.below={pt:toPoint(t),id:block.dataset.paragraph};
    }
    if(!solid)for(const scale of [.48,.52,.57,.39,.7]){
      const pt=p.getPointAtLength(p.getTotalLength()*scale).matrixTransform(m);
      if(document.elementFromPoint(pt.x,pt.y)?.closest('[data-word-native-shape]')===frame){list.painted=toPoint(pt);break}
    }
    return list;
  },solid);
  d.note(tag+'-points',hit);
  assert.ok(hit.painted&&hit.empty);if(solid)assert.match(hit.rotation,/rotate\(15deg\)/);else assert.equal(hit.fill,'none');
  const state=async()=>readNode(c,frame,n=>({selected:n.hasAttribute('data-selected'),outline:getComputedStyle(n).outlineStyle}));
  await d.pointer('mouseMoved',hit.painted,'none');await d.idle();
  assert.deepEqual(await state(),{selected:false,outline:'dashed'});
  await d.tap(hit.painted);assert.deepEqual(await state(),{selected:true,outline:'solid'});await c.shot(tag+'-object');
  const blank=hit.below?.pt??hit.empty;
  await d.pointer('mouseMoved',blank,'none');await d.tap(blank);assert.deepEqual(await state(),{selected:false,outline:'none'});
  const released=await d.cursor();d.note(tag+'-clear',{released});assert.ok(released?.id&&released.visible);await c.shot(tag+'-blank');
  const body=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.length>4);
  await d.clickGlyph(para(body),2);await d.idle();const cursor=await d.cursor();d.note(tag+'-text',{cursor});
  assert.equal(cursor.id,body.id);assert.equal(cursor.offset,2);assert.equal((await state()).selected,false);
  await d.stable();await c.shot(tag+'-body');
}
export async function checkShape(c){await inspectHit(c,await open(c,145),971,true,'j050-rotation');c.passed('UI-J050')}
export async function checkWire(c){await inspectHit(c,await open(c,153),903,false,'j050-connector');c.passed('UI-J050')}


const chart=page+' [data-word-chart="11"]',mark=chart+' .word-chart-part-outline:not([hidden])';
const chartPart='word/charts/inspection-pressure.xml',bookPart='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const series=w=>graphic(w,11).chart.plots[0].series;
const chartState=w=>({values:series(w).map(s=>s.values),legend:graphic(w,11).chart.legend?.position,
  categories:series(w).map(s=>s.categories),w:graphic(w,11).width,h:graphic(w,11).height,anchor:graphic(w,11).anchor});
const locate=(c,x,y)=>readNode(c,chart,(n,x,y)=>{
  const b=n.getBoundingClientRect(),scale=Math.min(b.width/640,b.height/320);
  return {x:b.left+b.width/2+(x-320)*scale,y:b.top+b.height/2+(y-160)*scale};
},x,y);
async function bars(d){
  await d.context.until(()=>d.node(chart+' img','n?.complete&&n.naturalWidth>0'),'rendered chart image');
  const image=await d.node(chart+' img','n.src');
  const pos=await readNode(d.context,chart+' img',img=>{
    const canvas=document.createElement('canvas');canvas.width=640;canvas.height=320;
    const ctx=canvas.getContext('2d');ctx.drawImage(img,0,0,640,320);
    const data=ctx.getImageData(0,0,640,320).data;
    let items=[];
    for(let x=10;x<630;x++){
      const points=[];
      for(let y=45;y<=254;y++){
        const i=(640*y+x)*4;
        if(data[i]===66&&data[i+1]===121&&data[i+2]===181&&data[i+3]===255)points.push(y);
      }
      if(points.length<40)continue;
      const prev=items.at(-1);
      if(prev?.right===x-1){prev.right=x;prev.top=Math.min(prev.top,points[0]);continue}
      items.push({left:x,right:x,top:points[0],bottom:points.at(-1)});
    }
    return items;
  });
  assert.equal(pos.length,3);
  return {image:sha(image),pos,part:await d.node(chart+' img','n.getAttribute("aria-description")')};
}
async function picked(d,tag,expected,pt){
  if(pt)await d.tap(pt);
  const state=await readNode(d.context,chart,n=>{
    const marks=[...n.querySelectorAll('.word-chart-part-outline:not([hidden])')];
    const m=marks[0];return {selected:n.hasAttribute('data-selected'),count:marks.length,id:m?.dataset.wordChartPart,label:m?.ariaLabel,
      position:m?.getBoundingClientRect().toJSON()};
  });
  d.note(tag,{pt,state});assert.equal(state.selected,true);assert.equal(state.id,expected);assert.equal(state.count,expected?1:0);
  if(expected){assert.ok(state.position.width>0&&state.position.height>0);await d.shot(tag)}
  return state;
}
async function pointSelection(d,tag){
  await d.show(chart);const initial=await bars(d),bar=initial.pos[1];
  d.note(tag+'-source',{initial,series:series(d.original),projection:chartState(d.original)});
  const pt=await locate(d.context,(bar.left+bar.right)/2,(bar.top+bar.bottom)/2);
  for(const [stage,expected]of [['whole',undefined],['plot','plot'],['series','series:0'],['point','point:0:1']]){
    const state=await picked(d,tag+'-'+stage,expected,pt);
    if(!expected)await d.shot(tag+'-whole');
    if(stage==='series')assert.match(state.label,/Measured/);
    if(stage==='point')assert.match(state.label,/Batch 32/);
  }
  return initial;
}
export async function checkChart(c){
  const d=await open(c,69);
  await pointSelection(d,'j069');
  for(const [stage,expected]of [['series','series:0'],['plot','plot'],['whole',undefined]]){
    await d.key('Escape');await picked(d,'j069-escape-'+stage,expected);
  }
  for(const [x,y,id] of [[320,16,'title'],[40,140,'axis:value'],[245,271,'axis:category']]){
    await picked(d,'j069-'+id.replace(':','-'),id,await locate(c,x,y));
  }
  await d.clickGlyph(para(d.original.blocks[0]),3);await d.gone(mark);
  await d.gone(chart+'[data-selected]');await d.stable();c.passed('UI-J069');
}


async function pixels(d,bar,expected){
  const scores=await readNode(d.context,chart+' img',(img,b)=>{
    const raster=document.createElement('canvas');raster.width=640;raster.height=320;
    const canvas=raster.getContext('2d');canvas.drawImage(img,0,0,640,320);
    const match=document.createElement('canvas');match.width=24;match.height=18;
    const ctx=match.getContext('2d',{willReadFrequently:true});
    const x=Math.floor((b.left+b.right)/2)-12,y=Math.floor((b.top+b.bottom)/2)-9;
    const painted=canvas.getImageData(x,y,24,18).data;
    const compare=label=>{
      let best=Infinity;
      for(let i=-1;i<=1.5;i+=.25)for(let j=-1;j<=1.5;j+=.25){
        ctx.fillStyle='#4279b5';ctx.fillRect(0,0,24,18);ctx.font='12px sans-serif';ctx.textAlign='center';
        ctx.fillStyle='#253549';ctx.fillText(label,12+i,13+j,125);
        const expected=ctx.getImageData(0,0,24,18).data;
        let score=0;for(let n=0;n<painted.length;n++)score+=Math.abs(expected[n]-painted[n]);
        best=Math.min(best,score);
      }
      return best;
    };
    return {'39':compare('39'),'49':compare('49'),blank:compare('')};
  },bar);
  d.note('j071-pixels',{expected,bar,scores});
  assert.ok(scores[expected]<scores.blank*.2&&scores[expected]<scores[expected==='39'?'49':'39']*.5);
}
const form='.form-popover form',submit=form+' button[type=submit]';
const apply=async d=>{await d.click(submit);await d.context.waitForForm();await d.idle()};
export async function checkPoint(c){
  const d=await open(c,69),initial=await pointSelection(d,'j071'),before=chartState(d.original);
  assert.deepEqual(before.values,[[42,39,52],[35,35,35]]);assert.equal(before.categories[0][1],'Batch 32');
  await pixels(d,initial.pos[1],'39');
  const input=form+' [aria-label="数据值（每行一个）"]';
  const openData=async(v,tag)=>{
    await d.click(tab('word-chart'));await d.click(ribbon+'[role=group][aria-label="编辑数据"] '+buttons('Measured'));
    await d.observe(input);assert.equal(await d.node(input,'n.value'),'42\n'+v+'\n52');await c.shot(tag);
  };
  await openData(39,'j071-original');
  const selection=await readNode(c,input,n=>({start:n.selectionStart,end:n.selectionEnd,value:n.value.slice(n.selectionStart,n.selectionEnd),focus:document.activeElement===n}));
  d.note('j071-current-point',{selection});assert.deepEqual(selection,{start:3,end:5,value:'39',focus:true});
  await d.typing('49');assert.equal(await d.node(input,'n.value'),'42\n49\n52');await apply(d);
  const after={...before,values:[[42,49,52],[35,35,35]]};
  assert.deepEqual(chartState(await d.word()),after);assert.equal((await d.status()).cursor,1);
  await d.show(chart);const changed=await bars(d);d.note('j071-updated',{changed,after});
  assert.notEqual(changed.image,initial.image);assert.ok(changed.pos[1].top<initial.pos[1].top);
  for(const i of [0,2])assert.deepEqual(changed.pos[i],initial.pos[i]);
  await pixels(d,changed.pos[1],'49');await c.shot('j071-changed');
  const at=(w,v)=>series(w)[0].values[1]===v&&series(w)[1].values.every(x=>x===35);
  await d.roundtrip(w=>at(w,39),w=>at(w,49));
  const saved=await d.save('j071',chart,chartState,[chartPart,bookPart]);
  const cache=[...xml(saved,chartPart).matchAll(/<c:val>[\s\S]*?<c:numCache>([\s\S]*?)<\/c:numCache>/gu)]
    .map(m=>[...m[1].matchAll(/<c:v>([\d.]+)<\/c:v>/gu)].map(t=>Number(t[1])));
  assert.deepEqual(cache,after.values);
  const sheet='xl/worksheets/sheet1.xml',from=unzipSync(d.zip[bookPart]),to=unzipSync(saved[bookPart]);
  const cells=z=>Object.fromEntries([...xml(z,sheet).matchAll(/<c\b[^>]*\br="([BCDE][234])"[^>]*><v>([\d.]+)<\/v>/gu)].map(m=>[m[1],Number(m[2])]));
  const old=cells(from),now=cells(to);
  d.note('j071-workbook',{cache,old,now,changed:diff(from,to)});assert.equal(old.B3,39);
  assert.deepEqual(now,{...old,B3:49});for(const key of ['C2','C3','C4'])assert.equal(now[key],35);
  const cold=await bars(d);assert.equal(cold.image,changed.image);
  await d.tap(await locate(c,11,12));await openData(49,'j071-recheck');await d.key('Escape');c.passed('UI-J071');
}
export async function checkLegend(c){
  const d=await open(c,69);await d.show(chart);
  await picked(d,'j070-chart',undefined,await locate(c,12,10));const old=await bars(d);
  const legend=await locate(c,80,307),left=await locate(c,28,160),box=await rect(c,chart);
  const state=await picked(d,'j070-before','legend',legend);
  for(const cancel of [true,false]){
    await d.pointer('mouseMoved',legend,'none',0);await d.pointer('mousePressed',legend,'left',1);
    await d.pointer('mouseMoved',{x:legend.x-8,y:legend.y-8},'left',1);await d.idle();
    await d.pointer('mouseMoved',left,'left',1);
    await d.observe(mark+'[data-word-chart-drag]');assert.deepEqual(await rect(c,chart),box);
    await c.shot(cancel?'j070-preview':'j070-drag');
    if(cancel)await d.key('Escape');await d.pointer('mouseReleased',left);await d.idle();
    if(cancel){
      await d.gone(mark+'[data-word-chart-drag]');const restored=await picked(d,'j070-restored','legend');
      assert.deepEqual(restored.position,state.position);await d.stable();
    }
  }
  const at=(w,pos)=>chartState(w).legend===pos;
  await c.until(async()=>at(await d.word(),'left'),'legend transferred to the left');
  const next=await bars(d);assert.ok(next.pos[0].left>old.pos[0].left);assert.deepEqual(await rect(c,chart),box);
  d.note('j070-moved',{old,next,box});await d.roundtrip(w=>at(w,'bottom'),w=>at(w,'left'));
  const saved=await d.save('j070',chart,chartState);
  assert.match(xml(saved,chartPart),/<c:legendPos val="l"/u);
  const drawing=z=>xml(z).match(/<w:drawing[ >][\s\S]*?<\/w:drawing>/u)?.[0];
  assert.ok(drawing(d.zip));assert.equal(drawing(d.zip),drawing(saved));assert.deepEqual(saved[bookPart],d.zip[bookPart]);
  await d.tap(await locate(c,10,10));await picked(d,'j070-cold-legend','legend',await locate(c,24,55));c.passed('UI-J070');
}

const diagram=page+' [data-word-diagram]';
const diagramModel=w=>w.blocks.find(b=>b.drawingKind==='diagram')?.diagram;
const activeDiagram=async(d,tag)=> {
  const info=await readNode(d.context,diagram,n=>({
    selected:n.hasAttribute('data-selected'),active:n.dataset.wordDiagramNode,
    labels:[...n.querySelectorAll('.word-diagram-label')].map(t=>t.textContent),
    nodes:[...n.querySelectorAll('[data-word-node-active]')].map(t=>({model:t.dataset.diagramModel,text:t.innerText,outline:getComputedStyle(t).outlineStyle})),
  }));d.note(tag,info);return info;
};
async function wholeDiagram(d,tag){
  await d.show(diagram);
  const pt=await readNode(d.context,diagram,n=>{
    const b=n.getBoundingClientRect();
    for(let y=b.top+3;y<b.bottom-3;y+=4)for(let x=b.left+4;x<b.right-4;x+=4)
      if(document.elementFromPoint(x,y)===n)return {x,y};
  });
  assert.ok(pt,'diagram background target');await d.tap(pt);
  const s=await activeDiagram(d,tag);assert.equal(s.selected,true);
  assert.equal(s.active,undefined);assert.deepEqual(s.nodes,[]);
  await d.shot(tag);return s;
}
async function selectNode(d,tag,label){
  const pt=await readNode(d.context,diagram,(n,label)=>{
    const t=[...n.querySelectorAll('.word-diagram-label')].find(t=>t.textContent===label);
    if(!t)return;
    const b=t.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2};
  },label);
  assert.ok(pt,'painted label '+label);await d.tap(pt);
  const s=await activeDiagram(d,tag);
  assert.equal(s.selected,true);assert.equal(s.nodes.length,1);assert.equal(s.nodes[0].text,label);
  assert.equal(s.nodes[0].outline,'solid');
  const data=diagramModel(await d.word()),model=data.nodes.find(n=>n.id===s.active);
  assert.equal(model?.text,label);await d.shot(tag);return model.id;
}
async function editMode(d,kind='word-diagram'){
  await d.observe(tab(kind));if(!await d.has(tab(kind)+'[aria-selected=true]'))await d.click(tab(kind));
}
const diagramChange=w=>{
  const m=diagramModel(w);return {edges:m.connections,nodes:m.nodes.map(t=>[t.id,t.text]),branches:m.hierarchy};
};
async function splitBack(d,tag){
  await wholeDiagram(d,tag+'-whole');
  const p=(await d.word()).blocks.find(b=>b.type==='paragraph'&&b.text?.length>4);await d.clickGlyph(para(p),1);await d.idle();
  const clear=await activeDiagram(d,tag+'-body');assert.equal(clear.selected,false);assert.equal(clear.active,undefined);assert.deepEqual(clear.nodes,[]);
  assert.equal((await d.cursor()).id,p.id);await d.shot(tag+'-body');
}
export async function checkDiagram(c){
  const d=await open(c,88),before=diagramModel(d.original);
  const gate=before.nodes.find(n=>n.text==='Gate review');assert.ok(gate);
  const original=await wholeDiagram(d,'j072-initial');
  // Authoritative data already says Gate review. The original cached
  // geometry deliberately contains a different label until refreshed.
  assert.deepEqual(original.labels,['Intake check','Prior review','Dispatch']);
  await editMode(d);await d.tool('刷新图形');
  const painted=async title=>(await d.node(diagram,'[...n.querySelectorAll(".word-diagram-label")].map(t=>t.textContent)'))[1]===title;
  await c.until(()=>painted('Gate review'),'local SmartArt cache refreshed');
  await d.roundtrip(()=>painted('Prior review'),()=>painted('Gate review'));
  const clean=await wholeDiagram(d,'j072-clean');assert.deepEqual(clean.labels,['Intake check','Gate review','Dispatch']);
  const selected=await selectNode(d,'j072-select','Gate review');assert.equal(selected,gate.id);
  await editMode(d);await d.tool('编辑节点文字');
  const field=form+' [aria-label="节点文字"]',next='Valve review';
  await d.observe(field);assert.equal(await d.node(field,'n.value'),'Gate review');
  await c.valueOf(field,next);await apply(d);
  const after=diagramModel(await d.word());assert.deepEqual(after.connections,before.connections);
  assert.deepEqual(after.nodes.filter(n=>n.id!==selected),before.nodes.filter(n=>n.id!==selected));
  assert.equal(after.nodes.find(n=>n.id===selected).text,next);
  assert.deepEqual((await activeDiagram(d,'j072-modified')).labels,['Intake check',next,'Dispatch']);
  await c.shot('j072-modified');
  await d.roundtrip(()=>painted('Gate review'),()=>painted(next));
  await wholeDiagram(d,'j072-after');await selectNode(d,'j072-again',next);await splitBack(d,'j072-return');
  const saved=await d.save('j072',diagram,diagramChange);
  for(const part of [after.parts.data,after.parts.drawing])assert.ok(xml(saved,part).includes(next));
  const cold=await wholeDiagram(d,'j072-restored');assert.deepEqual(cold.labels,['Intake check',next,'Dispatch']);
  assert.equal(await selectNode(d,'j072-resume',next),selected);c.passed('UI-J072');
}

const hierarchy=w=>diagramModel(w).hierarchy;
const nodeTitle=(items,title)=>items.find(n=>n.title===title);
async function treeLayout(d,tag,promoted){
  const nodes=hierarchy(await d.word()),node=title=>nodeTitle(nodes,title);
  const info=await readNode(d.context,diagram,n=>{
    const box=n.getBoundingClientRect();
    const y=Object.fromEntries([...n.querySelectorAll('.word-diagram-label')].map(t=>[t.textContent,t.getBoundingClientRect().top-box.top]));
    const connectors=[...n.querySelectorAll('svg path[d]')].filter(s=>s.getTotalLength()>15&&s.getAttribute('stroke')!=='transparent').map(s=>s.getAttribute('d'));
    return {y,connectors};
  });
  d.note(tag,{nodes,info});assert.equal(node('Gauge log').parentId,node(promoted?'Shift lead':'Intake').id);
  assert.equal(node('Gauge audit').parentId,node('Gauge log').id);
  assert.equal(info.connectors.length,7);
  assert.equal(Object.keys(info.y).length,7);
  close(info.y['Gauge log'],info.y[promoted?'Intake':'Flow check'],2);
  assert.ok(info.y['Gauge audit']>info.y['Gauge log']+35);return nodes;
}
export async function checkTree(c){
  const d=await open(c,140);
  await wholeDiagram(d,'j073-root');const before=await treeLayout(d,'j073-base',false);
  const target=nodeTitle(before,'Gauge log').id;
  const field=form+' select[aria-label="节点"]';
  for(const promote of [true,false]){
    const tag=promote?'j073-up':'j073-down',label=promote?'提升层级':'降低层级';
    await wholeDiagram(d,tag+'-all');assert.equal(await selectNode(d,tag+'-node','Gauge log'),target);
    await editMode(d);await d.tool(label);await d.observe(field);
    assert.deepEqual(await d.node(field,'[...n.options].map(o=>o.value)'),[target]);
    await c.shot(tag+'-pick');const old=hierarchy(await d.word());
    await apply(d);await d.show(diagram);const changed=await treeLayout(d,tag+'-updated',promote);
    const parent=nodeTitle(changed,'Gauge log').parentId;
    const order=changed.filter(n=>n.parentId===parent).map(n=>n.title);
    d.note(tag+'-order',{order});if(promote)assert.equal(order.indexOf('Gauge log'),order.indexOf('Intake')+1);
    if(!promote)assert.deepEqual(changed,before);
    const same=(w,nodes)=>JSON.stringify(hierarchy(w))===JSON.stringify(nodes);
    await d.roundtrip(w=>same(w,old),w=>same(w,changed));await d.show(diagram);
    await d.save(tag,diagram,diagramChange);
    await treeLayout(d,tag+'-reopen',promote);
    await wholeDiagram(d,tag+'-cold-all');assert.equal(await selectNode(d,tag+'-cold-node','Gauge log'),target);
  }
  c.passed('UI-J073');
}
export async function checkLocal(c){
  const d=await open(c,133),dialog='.word-diagram-editor[open]';
  const field=i=>dialog+' input[aria-label="节点文字 '+(i+1)+'"]',ok=dialog+' button[type=submit]';
  const start=['进站','校准','放行'],changed=['进站','放行','复核'];
  const preview=()=>d.node(dialog,'[...n.querySelectorAll(".word-diagram-preview span")].map(t=>t.textContent)');
  const read=()=>d.node(dialog,'[...n.querySelectorAll(".word-diagram-inputs input")].map(t=>t.value)');
  const names=w=>diagramModel(w)?.nodes.filter(n=>n.type==='node').map(n=>n.text);
  await d.click(tab('insert'));await d.tool('流程图');await d.observe(dialog);
  for(const [i,name] of start.entries())await c.valueOf(field(i),name);
  assert.deepEqual(await preview(),start);await c.shot('j074-create');await d.click(ok);await d.gone(dialog);
  await d.observe(diagram);assert.deepEqual(names(await d.word()),start);
  await d.roundtrip(w=>!diagramModel(w),w=>names(w)?.join()==start.join());
  const old=await d.word(),drawing=old.blocks.find(b=>b.drawingKind==='diagram');
  const edit=async tag=>{
    const s=await wholeDiagram(d,tag);await editMode(d);await d.tool('文本窗格');await d.observe(dialog);
    return s.labels;
  };
  for(const cancel of [true,false]){
    const tag=cancel?'j074-cancel':'j074-submit';
    assert.deepEqual(await edit(tag+'-basis'),start);assert.deepEqual(await read(),start);
    await c.valueOf(field(1),'复核');
    await d.click(dialog+' .word-diagram-inputs>div:nth-child(2) '+buttons('↓'));
    const edited=await read(),cards=await preview();d.note(tag,{edited,cards});
    assert.deepEqual(edited,changed);assert.deepEqual(cards,changed);await c.shot(tag);
    if(cancel)await d.click(dialog+' '+buttons('取消'));else await d.click(ok);
    await d.gone(dialog);assert.deepEqual(names(await d.word()),cancel?start:changed);
    assert.equal((await d.status()).cursor,cancel?1:2);
  }
  await d.roundtrip(w=>names(w)?.join()===start.join(),w=>names(w)?.join()===changed.join());
  const saved=await d.save('j074',diagram,diagramChange),cold=await d.word();
  assert.equal(cold.blocks.filter(b=>b.drawingKind==='diagram').length,1);assert.ok(graphic(cold,drawing.drawingId));
  for(const k of ['data','drawing'])assert.ok(xml(saved,diagramModel(cold).parts[k]).includes('复核'));
  assert.deepEqual(await edit('j074-cold-pane'),changed);assert.deepEqual(await read(),changed);assert.deepEqual(await preview(),changed);
  await c.shot('j074-reopen');await d.click(dialog+' '+buttons('取消'));c.passed('UI-J074');
}

export async function checkCanvas(c) {
  const d=await open(c,117),surface=page+' [data-word-shape-group="75"][data-word-locked-canvas]';
  const component=surface+' [data-diagram-model="103"]';
  const review=d.original.blocks.find(b=>b.text?.startsWith('Unrelated review note'));
  assert.ok(review);const p=para(review);
  const paint=()=>readNode(c,surface,n=>{
    const b=n.getBoundingClientRect();
    return {w:b.width,h:b.height,children:[...n.querySelectorAll('[data-diagram-model]')].map(t=>{
      const r=t.getBoundingClientRect();
      return {id:t.dataset.diagramModel,parent:t.parentElement.closest('[data-diagram-model]')?.dataset.diagramModel,
        x:r.x-b.x,y:r.y-b.y,w:r.width,h:r.height};
    })};
  });
  const state=()=>readNode(c,surface,n=>({
    active:n.matches(':focus'),notice:getComputedStyle(n,'::after').content,
    controls:[...n.querySelectorAll('button,[data-word-group-child],[data-selected]')].filter(t=>t.getClientRects().length).length,
  }));
  await d.show(surface);const baseline=await paint();assert.ok(baseline.children.some(t=>t.id==='103'&&t.parent==='102'));
  await d.click(component);const feedback=await state();d.note('j056-locked',{feedback,baseline});
  assert.equal(feedback.active,true);assert.equal(feedback.controls,0);assert.match(feedback.notice,/锁定/);await c.shot('j056-locked');
  await d.clickGlyph(p,9);await d.idle();const released=await state();d.note('j056-note',{released,cursor:await d.cursor()});
  assert.equal(released.active,false);assert.equal(released.controls,0);assert.equal((await d.cursor()).offset,9);
  const expected=review.text.slice(0,9)+' check'+review.text.slice(9);
  await d.typing(' check');await d.expect(p,expected);assert.equal((await d.status()).cursor,1);
  await d.roundtrip(()=>d.text(p).then(x=>x===review.text),()=>d.text(p).then(x=>x===expected));
  await c.shot('j056-updated');
  const project=w=>w.blocks.filter(b=>b.drawingId==='75'||b.id===review.id).map(b=>[b.text,b.width,b.height,b.group]);
  const saved=await d.save('j056',surface,project,['word/document.xml']);
  const tree=z=>xml(z).match(/<lc:lockedCanvas\b[^>]*>[\s\S]*?<\/lc:lockedCanvas>/u)?.[0];
  assert.ok(tree(d.zip));assert.equal(tree(d.zip),tree(saved));assert.deepEqual(await paint(),baseline);
  await d.expect(p,expected);await d.click(component);assert.equal((await state()).active,true);c.passed('UI-J056');
}

async function paintedPoint(d,id){
  await d.show(shape(id));
  const pt=await readNode(d.context,shape(id),n=>{
    const b=n.getBoundingClientRect();
    for(let y=b.top+9;y<b.bottom-5;y+=5)for(let x=b.left+9;x<b.right-5;x+=5){
      const hit=document.elementFromPoint(x,y);
      if(hit?.closest('[data-word-native-shape]')===n&&hit.closest('svg')&&!hit.closest('button'))return {x,y};
    }
  });
  assert.ok(pt,'native shape surface '+id);return pt;
}
const outline=(d,id)=>readNode(d.context,shape(id),n=>[...n.querySelectorAll('.word-native-shape-outline > path')].map(p=>p.getAttribute('d')));
const shapeState=w=>[920,921,922].map(id=>{
  const graphicItem=graphic(w,id),g=graphicItem.geometryDetail;
  return {id,width:graphicItem.width,height:graphicItem.height,adjustments:g.adjustments,paths:g.paths.map(p=>p.d)};
});
export async function checkPath(c){
  const d=await open(c,138),id=921,frame=shape(id),grip=frame+' [data-word-path-point="0:2:0"]';
  const base=shapeState(d.original),other=await outline(d,922);
  const read=()=>readNode(c,frame,n=>{
    const at=p=>[Math.round(p.x*10)/10,Math.round(p.y*10)/10];
    const points=Object.fromEntries([...n.querySelectorAll('[data-word-path-point]')].map(p=>{
      const b=p.getBoundingClientRect();return [p.dataset.wordPathPoint,at({x:b.left+b.width/2,y:b.top+b.height/2})];
    }));
    const tangents=[...n.querySelectorAll('.word-path-tangents line')].map(l=>{
      const m=l.getScreenCTM();
      return [at(new DOMPoint(l.x1.baseVal.value,l.y1.baseVal.value).matrixTransform(m)),at(new DOMPoint(l.x2.baseVal.value,l.y2.baseVal.value).matrixTransform(m))];
    });
    const count=s=>[...n.querySelectorAll(s)].filter(q=>q.getClientRects().length).length;
    return {points,tangents,resizes:count('[data-word-resize]'),handles:count('[data-word-path-point]'),curve:n.querySelector('svg > path').getAttribute('d')};
  });
  const original=await outline(d,id);
  for(const cancel of [true,false]){
    await d.tap(await paintedPoint(d,id),0,'right');await d.click('[role=menuitem][aria-label="编辑路径点"]');
    await d.observe(grip);const old=await read();d.note('j058-controls',{old});
    assert.equal(old.resizes,0);assert.ok(old.handles>2&&old.tangents.length>=2);
    const from=await c.mousePoint(grip),to={x:from.x-28,y:from.y+18};
    await d.pointer('mousePressed',from,'left',1);await d.pointer('mouseMoved',to,'left',1);
    await c.until(async()=>(await read()).curve!==old.curve,'Bézier curve preview changes');
    const changed=await read();d.note('j058-preview',{from,to,changed,cancel});
    const near=(a,b)=>Math.hypot(a[0]-b[0],a[1]-b[1])<1;
    assert.equal(changed.tangents.flat().filter(p=>near(p,changed.points['0:2:0'])).length,2);
    assert.ok(near(changed.points['0:2:0'],[to.x,to.y]));assert.ok(!near(old.points['0:2:0'],changed.points['0:2:0']));
    assert.ok(near(old.points['0:2:1'],changed.points['0:2:1']));
    await c.shot(cancel?'j058-cancel':'j058-commit');
    if(cancel)await d.key('Escape');await d.pointer('mouseReleased',to);await d.idle();
    await d.gone(frame+'[data-word-path-edit]');
    if(cancel){assert.deepEqual(await outline(d,id),original);await d.stable()}
    else{
      await c.until(async()=>(await d.status()).cursor===1,'path edit committed');
      const after=shapeState(await d.word());
      assert.deepEqual(after[2],base[2]);assert.deepEqual(after[0],base[0]);assert.notDeepEqual(after[1].paths,base[1].paths);
      assert.equal((await outline(d,id))[0],changed.curve);
      await d.roundtrip(w=>shapeState(w)[1].paths[0]===base[1].paths[0],w=>shapeState(w)[1].paths[0]===after[1].paths[0]);
    }
    if(!await d.has(frame+'[data-selected]'))await d.tap(await paintedPoint(d,id));
    const exit=await readNode(c,frame,n=>[...['[data-word-path-point]','[data-word-resize]']].map(q=>[...n.querySelectorAll(q)].filter(b=>b.getClientRects().length).length));
    assert.deepEqual(exit,[0,8]);assert.deepEqual(await outline(d,922),other);
  }
  const saved=await d.save('j058',frame,shapeState,['word/document.xml']);assert.match(xml(saved),/<a:quadBezTo><a:pt x="-?\d+" y="-?\d+"\/><a:pt x="w" y="vc"\/><\/a:quadBezTo>/u);c.passed('UI-J058');
}

export async function checkArrow(c){
  const d=await open(c,138),id=920,frame=shape(id),base=shapeState(d.original);
  const handles=frame+' [data-word-shape-adjustment]',grip=i=>frame+' [data-word-shape-adjustment="'+i+'"]';
  const select=async()=>{
    if(!await d.has(frame+'[data-selected]'))await d.tap(await paintedPoint(d,id));
    await d.observe(handles);
    return readNode(c,frame,n=>[...n.querySelectorAll('[data-word-shape-adjustment]')].map(h=>({
      i:+h.dataset.wordShapeAdjustment,x:parseFloat(h.style.left),y:parseFloat(h.style.top)})));
  };
  const controls=await select();assert.equal(controls.length,2);
  const h=controls.find(p=>p.x===0).i,w=controls.find(p=>p.i!==h).i;
  const inspect=async(stage,change,resize=false)=>{
    const before=shapeState(await d.word()),old=(await d.status()).cursor;
    await select();await change();await c.until(async()=>(await d.status()).cursor===old+1,'adjust '+stage);await d.idle();
    const after=shapeState(await d.word()),positions=await select(),visible=await outline(d,id);
    const bounds=await readNode(c,frame,n=>{
      const svg=n.querySelector('.word-native-shape-outline'),v=svg.viewBox.baseVal,p=svg.querySelector('path');
      const b=p.getBBox();return {w:v.width,h:v.height,x:b.x,y:b.y,right:b.x+b.width,bottom:b.y+b.height};
    });
    d.note(stage,{after,positions,bounds,cursor:old+1});
    assert.ok(bounds.x>=-1&&bounds.y>=-1&&bounds.right<=bounds.w+1&&bounds.bottom<=bounds.h+1);
    assert.ok(positions.every(p=>p.x>=-.01&&p.y>=-.01&&p.x<=100.01&&p.y<=100.01));
    if(resize)assert.ok(after[0].width>before[0].width);else{
      assert.equal(after[0].width,before[0].width);assert.equal(after[0].height,before[0].height);
      assert.notDeepEqual(after[0].adjustments,before[0].adjustments);
    }
    assert.notDeepEqual(after[0].paths,before[0].paths);assert.deepEqual(after.slice(1),base.slice(1));
    assert.deepEqual(visible,after[0].paths);
    await c.shot(stage);
    const same=(w,x)=>JSON.stringify(shapeState(w))===JSON.stringify(x);
    await d.roundtrip(w=>same(w,before),w=>same(w,after));
  };
  const key=async(i,name)=>{await d.node(grip(i),'n.focus({preventScroll:true})');await d.key(name)};
  await inspect('j057-first',()=>d.drag(grip(h),0,8));await inspect('j057-second',()=>d.drag(grip(w),-17,0));
  await inspect('j057-key',()=>key(h,'ArrowUp'));await inspect('j057-limit',()=>d.drag(grip(w),310,0));
  await inspect('j057-resize',()=>d.drag(frame+' [data-word-resize="1,0"]',45,0),true);
  await inspect('j057-repeat',()=>d.drag(grip(h),0,-6));
  await d.save('j057',frame,shapeState,['word/document.xml']);c.passed('UI-J057');
}

const picture=id=>page+' [data-word-picture="'+id+'"]';
const pane=id=>'.word-object-pane [data-word-object="'+id+'"] .word-object-name';
const dimensions=axis=>ribbon+'input[aria-label="图片'+axis+'度（厘米）"]';
const layerData=w=>[2,3,4].map(id=>{const p=graphic(w,id);return {id:p.drawingId,name:p.name,alt:p.alt,w:p.width,h:p.height,anchor:p.anchor}});
export async function checkLayer(c){
  const d=await open(c,35);await d.click(tab('view'));await d.tool('选择窗格');
  const selected=async (id,tag)=>{
    await d.observe(pane(id)+'[aria-pressed=true]');await d.observe(picture(id)+'[data-selected]');
    await editMode(d,'picture');const w=await d.word();
    const state=await c.evaluate('('+function(){
      const objects=[...document.querySelectorAll('.word-object-name[aria-pressed=true]')].map(n=>[n.closest('[data-word-object]').dataset.wordObject,n.textContent]);
      const selected=[...document.querySelectorAll('.office-page [data-word-picture][data-selected]')].map(p=>[p.dataset.wordPicture,p.querySelector('img')?.alt]);
      return {objects,selected};
    }+')()');
    const width=await d.node(dimensions('宽'),'n.valueAsNumber'),height=await d.node(dimensions('高'),'n.valueAsNumber'),p=graphic(w,id);
    d.note(tag,{state,width,height,layers:layerData(w)});
    assert.deepEqual(state.objects,[[String(id),p.name]]);assert.deepEqual(state.selected,[[String(id),p.alt]]);
    close(width,p.width*2.54/72,.02);close(height,p.height*2.54/72,.02);await c.shot(tag);
  };
  await d.click(pane(3));await selected(3,'j051-initial');
  // D035 is already overlapping. Give the red marker a distinct size
  // so stale picture properties cannot accidentally satisfy the test.
  const original=layerData(d.original);await d.change(dimensions('宽'),3.1);
  await c.until(async()=>(await d.status()).cursor===1,'resize one shared-area marker');
  const updated=layerData(await d.word());assert.deepEqual(updated[0],original[0]);assert.notEqual(updated[1].w,original[1].w);
  await d.roundtrip(w=>layerData(w)[1].w===original[1].w,w=>layerData(w)[1].w===updated[1].w);
  const overlaps=async()=>{
    await d.show(picture(3));
    const left=await rect(c,picture(2)),right=await rect(c,picture(3)),green=await rect(c,picture(4));
    const point={x:(right.x+green.x)/2,y:right.y+right.h*.38};
    assert.ok(point.x>left.x&&point.x<left.x+left.w&&point.x<right.x+right.w);
    const stack=await c.evaluate('document.elementsFromPoint('+point.x+','+point.y+').map(n=>n.closest("[data-word-picture]")?.dataset.wordPicture).filter(Boolean)');
    d.note('j051-overlap',{left,right,green,point,stack});assert.deepEqual([...new Set(stack)].slice(0,2),['3','2']);
    return point;
  };
  const pt=await overlaps();await d.tap(pt);await selected(3,'j051-red');await d.tap(pt,1);await selected(2,'j051-cycle');
  await d.tap(pt);await selected(3,'j051-red-again');await d.click(pane(2));await selected(2,'j051-pane');
  const blank=await readNode(c,page,n=>{const b=n.getBoundingClientRect();return {x:b.left+12,y:b.top+Math.max(60,240-b.top)}});
  await d.tap(blank);await d.gone(picture(2)+'[data-selected]');await d.gone('.word-object-name[aria-pressed=true]');
  await c.shot('j051-clear');await d.save('j051',picture(3),layerData,['word/document.xml']);
  await overlaps();c.passed('UI-J051');
}

const art=page+' .word-text-box[data-word-art="textArchUp"]';
const artModels=w=>w.blocks.filter(b=>b.box?.wordArtPreset);
const artState=w=>artModels(w).map(b=>({id:b.drawingId,w:b.width,h:b.height,preset:b.box.wordArtPreset,paragraphs:b.box.paragraphs}));
export async function checkArt(c){
  const d=await open(c,146),original='VALVE RETURN',changed='VALVE CHECK';
  assert.equal(artModels(d.original).length,0);
  const painted=async(tag,expected)=>{
    await d.show(art);
    const info=await readNode(c,art,n=>{
      const path=n.querySelector('svg path'),text=n.querySelector('svg text'),warp=text.querySelector('textPath');
      const first=text.getStartPositionOfChar(0),mid=text.getStartPositionOfChar(Math.floor(text.getNumberOfChars()/2));
      return {word:text.textContent,stroke:text.getAttribute('stroke'),width:text.getAttribute('stroke-width'),
        fill:text.getAttribute('fill'),shadow:getComputedStyle(text).filter,warp:warp.getAttribute('href')==='#'+path.id,
        rise:first.y-mid.y,curve:path.getAttribute('d'),box:n.getBoundingClientRect().toJSON(),
        handles:n.querySelectorAll('[data-word-resize]').length,
        other:[...document.querySelectorAll('.office-page [data-word-paper-text]')].map(p=>p.textContent).join(' ')};
    });
    const model=artState(await d.word());d.note(tag,{info,model});assert.equal(model.length,1);
    assert.equal(model[0].preset,'textArchUp');const run=model[0].paragraphs[0].runs[0];assert.equal(run.text,expected);
    assert.equal(run.glyphShadow,true);assert.deepEqual(run.shadowProperties,{color:'#000000',direction:45,distance:2,blur:3,alpha:.45});
    assert.deepEqual(run.glyphOutline,{color:'#123149',width:.75});
    assert.equal(info.stroke,run.glyphOutline.color);assert.equal(info.width,'0.75');
    assert.equal(info.word,expected);assert.equal(info.fill.toUpperCase(),'#166080');assert.ok(info.warp&&info.rise>4);
    assert.match(info.shadow,/drop-shadow\(/u);assert.equal(info.handles,8);
    assert.doesNotMatch(info.other,/VALVE (?:RETURN|CHECK)/u);await c.shot(tag);
    return {info,model:model[0]};
  };
  const choose=async()=>{
    await d.show(art);await d.click(art);await d.observe(art+'[data-selected]');await d.node(art,'n.focus({preventScroll:true})');
  };
  const field=form+' input[aria-label="艺术字正文"]';
  await d.click(tab('insert'));await d.tool('插入艺术字');await d.observe(field);
  await c.valueOf(field,original);await c.valueOf(form+' select[aria-label="形态"]','textArchUp');
  await c.valueOf(form+' input[aria-label="文字颜色"]','#166080');
  await c.valueOf(form+' select[aria-label="文字效果"]','outlineShadow');await c.shot('j068-form');await apply(d);
  const before=await painted('j068-insert',original);
  const has=(w,s)=>artModels(w).length===1&&artModels(w)[0].box.paragraphs[0].text===s;
  await d.roundtrip(w=>artModels(w).length===0,w=>has(w,original));
  await choose();await d.press('F2','F2',113);
  const input=art+' textarea[aria-label="艺术字正文"]';await d.observe(input);
  assert.equal(await d.node(input,'n.value'),original);await d.node(input,'n.setSelectionRange(6,12)');
  await d.typing('CHECK');assert.equal(await d.node(input,'n.value'),changed);
  await c.shot('j068-replace');await d.key('Enter');await d.gone(input);
  await c.until(async()=>has(await d.word(),changed),'commit edited WordArt heading');
  const modified=await painted('j068-edited',changed);
  assert.equal(modified.info.curve,before.info.curve);assert.equal(modified.model.id,before.model.id);
  await d.roundtrip(w=>has(w,original),w=>has(w,changed));
  await choose();const resize=art+' [data-word-resize="1,1"]';
  await d.drag(resize,50,20,true);assert.deepEqual(artState(await d.word()),[modified.model]);
  if(!await d.has(art+'[data-selected]'))await choose();
  await d.drag(resize,50,20);await c.until(async()=>artModels(await d.word())[0]?.width>modified.model.w,'WordArt resize');
  const large=await painted('j068-enlarged',changed);
  assert.ok(large.info.box.width>modified.info.box.width+20&&large.info.box.height>modified.info.box.height+5);
  assert.deepEqual(large.model.paragraphs,modified.model.paragraphs);assert.equal(large.model.id,modified.model.id);
  await d.roundtrip(w=>artModels(w)[0].width===modified.model.w,w=>artModels(w)[0].width===large.model.w);
  const saved=await d.save('j068',art,artState,['word/document.xml']),source=xml(saved);
  assert.equal(source.split(changed).length,2);assert.ok(!source.includes(original));
  assert.match(source,/<a:prstTxWarp prst="textArchUp"/u);
  for(const term of ['shadow','textOutline'])assert.equal(source.split('<w14:'+term+' ').length,2);
  assert.deepEqual((await painted('j068-reopened',changed)).model,large.model);c.passed('UI-J068');
}

export async function treeActions(c){
  const d=await open(c,140),t=probe(c,d.name);
  writeFileSync(join(c.savedChecklistSamples,'input-'+d.name),readFileSync(d.path));
  const [{id}]=(await t.read({scope:'drawings'})).items;
  const model=async()=>(await t.read({scope:'drawings',id})).item.diagram;
  const labels=m=>m.hierarchy.map(node=>node.title).filter(Boolean).sort();
  const verify=async tag=>{
    const m=await model(),view=await activeDiagram(d,tag);
    assert.deepEqual(view.labels.filter(Boolean).sort(),labels(m));
    const ids=new Set(m.nodes.map(node=>node.id));
    for(const e of m.connections)assert.ok(ids.has(e.sourceId)&&ids.has(e.destinationId));
    const lines=m.cachedDrawing.filter(i=>i.vectorPaths?.length).length;
    assert.equal(lines,m.hierarchy.length-1);
    const read=await t.read({scope:'diagrams',id,limit:100});
    for(const row of m.hierarchy.filter(n=>n.parentId)){
      const node=read.items.find(item=>item.id===row.id);
      assert.equal(node.parentId,row.parentId);
      assert.equal(node.order,m.hierarchy.filter(n=>n.parentId===row.parentId).indexOf(row));
    }
    t.report('tree-'+tag,{read,model:m,lines});
    return m;
  };
  const pick=async(tag,title)=>{
    await wholeDiagram(d,tag+'-whole');await selectNode(d,tag+'-node',title);await editMode(d);
  };
  async function act(tag,title,button,value){
    await pick(tag,title);
    const before=await model(),depth=(await d.status()).cursor;
    await d.tool(button);
    if(value!==undefined){
      const entry=form+' [aria-label="节点文字"]';
      await d.observe(entry);await c.valueOf(entry,value);await apply(d);
    }else if(button==='移动分支'){
      const field=form+' select[aria-label="新父节点"]';await d.observe(field);
      const ids=await d.node(field,'Array.from(n.options,o=>o.value)');
      for(const name of [title,'Gauge audit','Intake'])assert.ok(!ids.includes(nodeTitle(before.hierarchy,name).id));
      await d.change(field,nodeTitle(before.hierarchy,'Spillway').id);await apply(d);
    }else if(button==='提升层级'||button==='降低层级'){
      await d.observe(form+' select[aria-label="节点"]');await apply(d);
    }
    await c.until(async()=>(await d.status()).cursor===depth+1,tag+' one edit');await d.idle();
    const after=await verify(tag);
    await c.shot(tag+'-links');assert.notDeepEqual(after,before);
    await d.roundtrip(w=>JSON.stringify(diagramModel(w))===JSON.stringify(before),
      w=>JSON.stringify(diagramModel(w))===JSON.stringify(after));
    assert.deepEqual(await model(),after);
    return after.hierarchy;
  }
  const original=await verify('input');
  const node=(list,label)=>nodeTitle(list,label),parent=(list,title)=>node(list,title).parentId;
  const intake=node(original.hierarchy,'Intake').id,spillway=node(original.hierarchy,'Spillway').id;
  const first=await act('child','Intake','添加子节点','Release');
  const added=node(first,'Release').id;
  assert.equal(parent(first,'Release'),intake);
  const earlier=await act('earlier','Release','节点前移');
  assert.deepEqual(earlier.filter(n=>n.parentId===intake).map(n=>n.title),['Flow check','Release','Gauge log']);
  const up=await act('up','Release','提升层级');
  assert.equal(parent(up,'Release'),node(up,'Shift lead').id);
  const down=await act('down','Release','降低层级');
  assert.equal(parent(down,'Release'),intake);
  const moved=await act('branch','Gauge log','移动分支');
  assert.equal(parent(moved,'Gauge log'),spillway);
  assert.equal(parent(moved,'Gauge audit'),node(moved,'Gauge log').id);
  const deleted=await act('remove','Flow check','删除节点');
  assert.ok(!deleted.some(n=>n.title==='Flow check'));
  assert.equal(node(deleted,'Release').id,added);
  await pick('sync','Release');const depth=(await d.status()).cursor;
  await d.tool('刷新图形');await d.idle();
  const fresh=await verify('synced');
  assert.deepEqual(fresh.hierarchy,deleted);
  assert.equal((await d.status()).cursor,depth);
  d.note('refresh',{before:depth,after:(await d.status()).cursor});
  await splitBack(d,'exit-tree');
  const saved=await d.save('tree',diagram,diagramChange,['word/diagrams/data1.xml','word/diagrams/drawing1.xml']);
  for(const [part,value] of Object.entries(fresh.parts))if(['layout','quickStyle','colors'].includes(part))
    assert.deepEqual(saved[value],d.zip[value]);
  assert.deepEqual(await verify('cold'),fresh);
  await pick('cold-branch','Gauge audit');
  c.passed('UI-T402 native SmartArt subtree actions and cache');
}
