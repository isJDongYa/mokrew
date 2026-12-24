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
import {strFromU8,strToU8} from 'fflate';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';

export const tabAlignmentFiles=['docx-17-paragraph-surfaces-and-tabs.docx'];
export const bidirectionalFiles=['docx-66-cedar-well-trilingual-wrapping.docx'];
export const anchorFiles=['docx-24-gantry-clearance-anchors.docx'];

const paragraph=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
async function copy(ctx,d,id,text,from,to,reverse=false) {
  const p=paragraph(id);
  const selected=await d.select(p,p,from,to,reverse);
  const result=await ctx.evaluate(`(()=>{
    const data=new DataTransfer();
    const event=new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true});
    document.querySelector('.document-body').dispatchEvent(event);
    return {text:data.getData('text/plain'),nativePrevented:event.defaultPrevented};
  })()`);
  assert.equal(selected,text.slice(from,to));
  assert.ok(result.nativePrevented);
  assert.equal(result.text,selected);
  return result.text;
}

async function exercise(ctx,api,commands,inspect){
  const {test,d,reopen}=api;
  const state=async(label,depth)=>{
    await ctx.until(async()=>(await d.status()).cursor===depth,label+' undo cursor');
    return inspect(label,depth);
  };
  let previous=await state('initial',0);
  await ctx.shot('initial');
  for(const [i,{label,command,apply}]of commands.entries()){
    if(apply)await apply();
    else await test.edit(command);
    const next=await state(label,i+1);
    await ctx.shot(label);
    await d.history('撤销');
    assert.deepEqual(await state(label+'-undo',i),previous);
    await d.history('重做');
    assert.deepEqual(await state(label+'-redo',i+1),next);
    previous=next;
  }
  const xml=await reopen();
  const edit='button.document-mode[aria-label="编辑"]';
  if(await ctx.evaluate('!!document.querySelector('+JSON.stringify(edit)+')'))await ctx.mouseClick(edit);
  await d.observe('.document-body .office-page p[data-word-paper-text]');
  assert.deepEqual(await inspect('cold',commands.length),previous);
  await ctx.shot('reopened');
  return xml;
}

function alignedTabs(selector){
  const p=document.querySelector(selector);
  if(!p)return;
  const page=p.closest('.office-page'),scale=page.getBoundingClientRect().width/page.offsetWidth;
  const origin=p.getBoundingClientRect().left;
  const width=n=>Math.round(n/scale*10)/10;
  const markers=[...p.querySelectorAll('[data-word-tab]')].map(span=>({
    width:width(span.getBoundingClientRect().width),leader:span.dataset.wordTabLeader,
  }));
  const range=new Range(),walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  let comma,right;
  for(let n;n=walk.nextNode();){
    const at=n.data.indexOf(',');
    if(at!==-1){
      range.setStart(n,at);
      range.setEnd(n,at+1);
      comma=width(range.getBoundingClientRect().left-origin);
    }
    if(n.data.endsWith('VERIFIED')){
      range.selectNodeContents(n);
      right=width(range.getBoundingClientRect().right-origin);
    }
  }
  return {markers,comma,right,text:p.textContent};
}

export async function checkTabLine(ctx){
  const api=sample(ctx,tabAlignmentFiles[0],'tab-line');
  const {test,d,capture}=api;
  await api.start();
  const id='word:para:E0000004';
  const row=await test.read({scope:'paragraph',id});
  const initial=row.paragraphFormat.tabStops;
  const next=initial.map((p,i)=>({...p,position:[165,307,320][i]}));
  const values=[row.text,row.text,'Intake A\t148,250\tVERIFIED'];
  const measured=[];
  const xml=await exercise(ctx,api,[
    {label:'tabs',command:{kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{tabStops:next}}},
    {label:'decimal',command:{kind:'word.editTextSelection',paragraphId:id,startOffset:9,endOffset:13,text:'148,250'}},
  ],async(label,n)=>{
    const text=values[n];
    const positions=(n?next:initial).map(s=>s.position);
    const aligned=(x,pos)=>Math.abs(x-pos*4/3)<2;
    const current=await ctx.until(async()=>{
      const row=await test.read({scope:'paragraph',id});
      return row.text===text && row.paragraphFormat.tabStops[1].position===positions[1] && row;
    },label+' AST positions');
    assert.deepEqual(current.paragraphFormat.tabStops.map(s=>s.position),positions);
    const geometry=await ctx.until(async()=>{
      const result=await ctx.evaluate('('+alignedTabs.toString()+')('+JSON.stringify(paragraph(id))+')');
      return result?.text===text && aligned(result.right,positions[1]) && aligned(result.comma,positions[0]) && result;
    },label+' decimal and right tabs');
    const copied=await copy(ctx,d,id,text,0,text.length);
    await capture(label,{positions,geometry,copied});
    assert.deepEqual(geometry.markers.map(m=>m.leader),['dot','underscore']);
    assert.ok(geometry.markers.every(m=>m.width>10));
    measured[n]=geometry.markers.map(m=>m.width);
    return {geometry,copied};
  });
  assert.ok(measured[1][1]>measured[0][1]&&measured[2][0]<measured[1][0]&&measured[2][1]<measured[1][1],JSON.stringify(measured));
  assert.match(xml,/w:pos="6140"/u);
  assert.match(xml,/148,250/u);
  ctx.passed('DOCX-07-ST-09');
}

function locateGlyphs(selector,at,length){
  const p=document.querySelector(selector);
  p.scrollIntoView({block:'center'});
  const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  const range=new Range(),boxes=[];
  let base=0;
  for(let node;node=walk.nextNode();){
    for(let i=0;i<node.length;i++){
      if(base+i<at||base+i>=at+length)continue;
      range.setStart(node,i);
      range.setEnd(node,i+1);
      const r=range.getBoundingClientRect();
      boxes.push({offset:base+i,text:node.data[i],x:r.left,y:r.top,w:r.width,h:r.height});
    }
    base+=node.length;
  }
  return boxes;
}

export async function checkBidirectionalHits(ctx){
  const api=sample(ctx,bidirectionalFiles[0],'rtl-stops');
  const {test,d,capture}=api;
  await api.start();
  const prefix='word:para:000066',id=prefix+'02',opposite=prefix+'03';
  const input=await test.read({scope:'paragraph',id});
  const other=await test.read({scope:'paragraph',id:opposite});
  const phrase='فحص ضغط المياه',at=input.text.indexOf(phrase);
  const gate=other.text.indexOf('Gate W42');
  assert.ok(at>2&&gate>2);
  assert.equal(other.paragraphFormat.bidi,true);
  const shifts=[other.text,other.text.replace('Gate W42','Gate W47')];
  const hit=async(id,text,start,sequence,rtl)=>{
    await d.expect(paragraph(id),text);
    const boxes=await ctx.evaluate('('+locateGlyphs.toString()+')('+JSON.stringify(paragraph(id))+','+start+','+sequence.length+')');
    assert.equal(boxes.map(g=>g.text).join(''),sequence);
    // An LTR run in an RTL paragraph may also include the CJK tail of
    // the line. Derive the visible run length from glyph boxes.
    const end=boxes.findIndex(b=>Math.abs(b.y-boxes[0].y)>boxes[0].h*.6);
    if(end>=0)boxes.splice(end);
    assert.ok(boxes.length>=(rtl?phrase.length:8));
    const stops=[];
    // At a change of direction either adjacent run can own a shared
    // boundary. Exercise both physical edges and every interior stop.
    for(let i=0;i<=boxes.length;i++){
      const last=i===boxes.length;
      const box=boxes[last?i-1:i];
      if(i>0&&!last&&Math.abs(box.y-boxes[i-1].y)<2)assert.ok((boxes[i-1].x-box.x)*(rtl?1:-1)>0,JSON.stringify(boxes));
      const px=box.x+box.w*(rtl!==last?.8:.2);
      for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{
        type,x:px,y:box.y+box.h*.5,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,
      });
      const here=await d.cursor();
      stops.push({...box,actual:here?.offset,px});
      assert.equal(here?.id,id);
    }
    console.log('stops',id,start,JSON.stringify(stops.map(t=>t.actual)));
    assert.deepEqual(stops.slice(1,-1).map(t=>t.actual),boxes.slice(1).map(t=>t.offset));
    assert.deepEqual([stops[0].actual,stops.at(-1).actual].sort((a,b)=>a-b),[start,start+boxes.length]);
    return stops;
  };
  await exercise(ctx,api,[{label:'gate',command:{kind:'word.editTextSelection',paragraphId:opposite,
    startOffset:gate+7,endOffset:gate+8,text:'7'}}],async(label,n)=>{
    await d.expect(paragraph(opposite),shifts[n]);
    const arabic=await hit(id,input.text,at,phrase,true);
    const latin=await hit(opposite,shifts[n],gate,shifts[n].slice(gate,shifts[n].indexOf('，')),false);
    const selected=[];
    for(const reverse of [false,true]){
      selected.push(await copy(ctx,d,id,input.text,at-2,at+phrase.length+3,reverse));
      selected.push(await copy(ctx,d,opposite,shifts[n],gate-7,gate+12,reverse));
    }
    assert.equal(selected[0],selected[2]);
    assert.equal(selected[1],selected[3]);
    const p=await test.read({scope:'paragraph',id:opposite});
    assert.equal(p.text,shifts[n]);
    assert.equal(p.paragraphFormat.bidi,true);
    await capture(label,{arabic,latin,selected,text:p.text});
    return {arabic:arabic.map(v=>v.actual),latin:latin.map(v=>v.actual),selected};
  });
  ctx.passed('DOCX-07-ST-08');
}

function textContours(id){
  const results=[];
  for(const page of document.querySelectorAll('.document-body .office-page[data-document-page]')){
    const box=page.getBoundingClientRect(),scale=box.width/page.offsetWidth;
    const here=v=>Math.round(v/scale*8)/8;
    const body=[];
    for(const p of page.querySelectorAll('p[data-paragraph="'+id+'"]')){
      const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      for(let node;node=walk.nextNode();){
        const range=new Range();
        range.selectNodeContents(node);
        for(const line of range.getClientRects()){
          if(line.width<1)continue;
          body.push({left:here(line.left-box.left),right:here(line.right-box.left),
            top:here(line.top-box.top),bottom:here(line.bottom-box.top)});
        }
      }
    }
    const pictures=[...page.querySelectorAll('.word-floating-layer [data-word-picture="1"]')].map(p=>{
      const r=p.getBoundingClientRect();
      return {x:here(r.x-box.x),y:here(r.y-box.y),width:here(r.width),height:here(r.height),wrap:p.dataset.wordWrap};
    });
    results.push({body,pictures});
  }
  return results;
}

export async function checkAnchorContour(ctx){
  const api=sample(ctx,anchorFiles[0],'anchor-lines');
  const {test,capture}=api;
  await api.start();
  const image=(await test.read({scope:'drawings'})).items.find(d=>d.id==='1');
  assert.equal(image.placement,'floating');
  const id=image.paragraphId;
  const geometry=[];
  const wrap=value=>({kind:'word.setImageProperties',drawingId:image.id,wrap:value});
  await exercise(ctx,api,[
    {label:'move',command:{kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{pageBreakBefore:true}}},
    {label:'remove-wrap',command:wrap('none')},
    {label:'restore-wrap',command:wrap('tight')},
  ],async(label,n)=>{
    const target=n===0?0:1;
    const shape=n===2?'none':'tight';
    const shown=await ctx.until(async()=>{
      const result=await ctx.evaluate('('+textContours.toString()+')('+JSON.stringify(id)+')');
      return result[target]?.pictures[0]?.wrap===shape && result;
    },label+' contour moved to sheet '+(target+1));
    const pages=await test.pages('page-'+label);
    const anchored=pages.map(p=>p.metrics.objects.filter(o=>o.id===image.id));
    const shapeCount=anchored.map(a=>a.length);
    const lines=shown.map(p=>p.body);
    const location=anchored[target]?.[0];
    const drawing=(await test.read({scope:'drawings'})).items.find(d=>d.id===image.id);
    const record={shapeCount,location,shown,resource:drawing.resourceId};
    await capture(label,record);
    assert.equal(drawing.resourceId,image.resourceId);
    assert.equal(drawing.paragraphId,id);
    assert.equal(shapeCount.reduce((a,b)=>a+b),1);
    assert.equal(location.anchorParagraph,id);
    assert.equal(location.wrap,shape);
    assert.equal(shown.flatMap(p=>p.pictures).length,1);
    if(n>0)assert.equal(lines[0].length,0);
    assert.ok(lines[target].length>2);
    geometry[n]=record;
    return record;
  });
  assert.ok(geometry[0].location.y>geometry[1].location.y);
  assert.notDeepEqual(geometry[1].shown[1].body,geometry[2].shown[1].body);
  assert.deepEqual(geometry[1],geometry[3]);
  ctx.passed('DOCX-07-FL-07');
}

export const kinsokuFiles=['docx-53-cedar-well-east-asian-typography.docx'];

function measureLineBreaks(selector){
  const p=document.querySelector(selector);
  if(!p)return;
  const scale=p.closest('.office-page').getBoundingClientRect().width/p.closest('.office-page').offsetWidth;
  const box=p.getBoundingClientRect(),width=n=>Math.round(n/scale*100)/100;
  const walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),range=new Range();
  const rows=[];
  for(let t;t=walk.nextNode();){
    for(let i=0;i<t.length;i++){
      range.setStart(t,i);
      range.setEnd(t,i+1);
      const r=range.getBoundingClientRect();
      const top=width(r.top-box.top);
      if(!rows.length||Math.abs(top-rows.at(-1).top)>3)rows.push({top,text:''});
      const row=rows.at(-1);
      row.text+=t.data[i];
      (row.starts??=[]).push(width(r.left-box.left));
      row.right=width(r.right-box.left);
    }
  }
  return {rows,width:width(box.width),spacing:parseFloat(getComputedStyle(p.querySelector('.word-run')).letterSpacing)||0,
    break:getComputedStyle(p).wordBreak,hyphens:getComputedStyle(p).hyphens,trim:getComputedStyle(p).getPropertyValue('text-spacing-trim'),
    hanging:Boolean(p.querySelector('.word-hanging-punctuation')),lineBreak:getComputedStyle(p).lineBreak};
}

export async function checkKinsokuGrid(ctx){
  const api=sample(ctx,kinsokuFiles[0],'grid-punctuation');
  const {d,test,capture,start}=api;
  const text='甲乙丙丁。戊己庚辛';
  const paragraphText='<w:p><w:pPr><w:kinsoku/><w:overflowPunct w:val="0"/><w:snapToGrid/>'+
    '<w:ind w:right="6180"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="PingFang SC" w:eastAsia="PingFang SC" w:hAnsi="PingFang SC"/>'+
    '<w:sz w:val="24"/><w:lang w:val="zh-CN" w:eastAsia="zh-CN"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
  const section='<w:sectPr><w:pgSz w:w="8640" w:h="10000"/><w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720"/></w:sectPr>';
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+paragraphText+section+'</w:body>'));
  await start();
  const word=await d.word();
  const id=word.blocks[0].id,sectionId=word.sections[0].id;
  const settings={type:'linesAndChars',linePitch:24,characterSpace:8192};
  const punctuation=overflowPunctuation=>({kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{overflowPunctuation}});
  const toggle=grid=>({kind:'word.setSectionLayout',sectionId,grid});
  const view=[];
  await exercise(ctx,api,[
    {label:'hang',command:punctuation(true)},
    {label:'grid',command:toggle(settings)},
    {label:'no-hang',command:punctuation(false)},
    {label:'clear',command:toggle(null)},
  ],async(label,n)=>{
    const hanging=n===1||n===2,grid=n===2||n===3;
    const value=await ctx.until(async()=>{
      const v=await ctx.evaluate('('+measureLineBreaks.toString()+')('+JSON.stringify(paragraph(id))+')');
      return v?.hanging===hanging&&(v.spacing>0)===grid&&v;
    },label+' painted grid and punctuation');
    const p=await test.read({scope:'paragraph',id});
    const {grid:layout}=(await d.word()).sections[0].pageLayout;
    await capture(label,{value,layout,format:p.paragraphFormat,sources:p.formatSources});
    assert.equal(p.text,text);
    assert.equal(p.paragraphFormat.kinsoku,true);
    assert.equal(p.paragraphFormat.overflowPunctuation,hanging);
    assert.equal(value.rows.map(r=>r.text).join(''),text);
    assert.ok(value.rows.every(r=>!r.text.startsWith('。')));
    assert.ok(Math.abs(value.width-(grid?Math.floor(51/14)*14*4/3:68))<.25);
    assert.ok(Math.abs(value.spacing-(grid?8/3:0))<.01);
    if(grid)assert.deepEqual(layout,settings);
    view[n]=value;
    return value;
  });
  assert.deepEqual(view[0].rows.map(r=>r.text),['甲乙丙','丁。戊己','庚辛']);
  assert.equal(view[1].rows[0].text,'甲乙丙丁。');
  assert.ok(view[1].rows[0].right>view[1].width);
  assert.ok(view[2].rows[0].right<view[2].width);
  assert.deepEqual(view[0],view[4]);
  ctx.passed('DOCX-07-ST-07');
}

export async function checkFloatFeedback(ctx){
  const api=sample(ctx,anchorFiles[0],'float-feedback');
  const {test,capture}=api;
  test.prepare(xml=>{
    const drawing=xml.match(/<w:drawing>.*?<\/w:drawing>/su)[0]
      .replaceAll(/dist([TB])="\d+"/gu,'dist$1="0"')
      .replace(/<wp:wrapTight.*?<\/wp:wrapTight>/su,'<wp:wrapTopAndBottom/>')
      .replaceAll(/cx="\d+" cy="\d+"/gu,'cx="914400" cy="508000"');
    const para=(id,text,image='')=>'<w:p w14:paraId="1735000'+id+'"><w:pPr><w:keepLines/><w:snapToGrid w:val="0"/>'+
      '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/></w:pPr><w:r>'+image+'<w:t>'+text+'</w:t></w:r></w:p>';
    const blocks=para(1,'Intake')+para(2,'Spillway')+para(3,'Discharge')+para(4,'Return')+para(5,'Anchor inspection',drawing)+para(6,'Finish');
    const section='<w:sectPr><w:pgSz w:w="8640" w:h="3720"/><w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720"/></w:sectPr>';
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+blocks+section+'</w:body>');
  });
  await api.start();
  const wrap=type=>({kind:'word.setImageProperties',drawingId:'1',wrap:type});
  const observed=[];
  await exercise(ctx,api,[
    {label:'free',command:wrap('none')},
    {label:'attached',command:wrap('top-bottom')},
  ],async(label,n)=>{
    const active=n!==1;
    const live=await ctx.until(async()=>{
      const data=await ctx.evaluate(`(()=>{
        const pic=document.querySelector('.document-body .word-floating-layer [data-word-picture="1"]');
        if(!pic)return;
        const p=document.querySelector('.document-body [data-paragraph="word:para:17350005"]');
        const r=pic.getBoundingClientRect(),w=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        let glyph;
        for(let t;t=w.nextNode();)if(t.data.includes('Anchor')){
          const range=new Range();range.selectNodeContents(t);
          glyph=range.getBoundingClientRect();break;
        }
        return {page:Number(pic.closest('.office-page').dataset.documentPage),
          anchor:Number(p.closest('.office-page').dataset.documentPage),
          status:pic.dataset.wordFloatResolution,period:pic.dataset.wordFloatPeriod,wrap:pic.dataset.wordWrap,
          clearance:glyph&&Math.round(glyph.top-r.bottom)};
      })()`);
      return data?.wrap===(active?'top-bottom':'none')&&data;
    },'paint '+label);
    const lines=await test.pages('feedback-'+label);
    const record={live,objects:lines.map(p=>p.metrics.objects),decisions:lines.map(p=>p.metrics.decisions),items:lines.map(p=>p.items.map(i=>i.text))};
    await capture(label,record);
    assert.equal(live.page,live.anchor);
    assert.equal(live.page,active?2:1);
    assert.deepEqual(record.items.flat(),['Intake','Spillway','Discharge','Return','Anchor inspection','Finish']);
    const repeated=record.decisions.flat().filter(t=>t.reason==='float-anchor-cycle');
    assert.equal(repeated.length,Number(active));
    if(active){
      assert.equal(live.period,'2');
      assert.equal(live.status,'pinned');
      assert.ok(live.clearance>=0);
      assert.equal(repeated[0].nodeId,'1');
    }
    observed[n]=record;
    return record;
  });
  assert.deepEqual(observed[0],observed[2]);
  ctx.passed('DOCX-07-FL-08');
}

function wrapParagraph(i,text,width,settings='',latin=false){
  const font=latin?'Courier New':'PingFang SC';
  return '<w:p w14:paraId="D205000'+i+'"><w:pPr>'+settings+'<w:snapToGrid w:val="0"/>'+
    '<w:spacing w:before="100" w:after="100" w:line="360" w:lineRule="exact"/><w:ind w:right="'+(7200-width*20)+'"/></w:pPr>'+
    '<w:r><w:rPr><w:rFonts w:ascii="'+font+'" w:hAnsi="'+font+'" w:eastAsia="PingFang SC"/><w:sz w:val="24"/>'+
    '<w:lang w:val="'+(latin?'en-US':'zh-CN')+'" w:eastAsia="zh-CN"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
}
function pageWith(segments){
  const section='<w:sectPr><w:pgSz w:w="8640" w:h="11220"/><w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720"/></w:sectPr>';
  return (xml,parts)=>{
    const settings='word/settings.xml';
    parts[settings]=strToU8(strFromU8(parts[settings]).replace('<w:defaultTabStop','<w:autoHyphenation/><w:defaultTabStop'));
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+segments.join('')+section+'</w:body>');
  };
}

const wrapId=i=>'word:para:D205000'+i;
const viaDialog=(ctx,d,label,i,values)=>({label,apply:async()=>{
  await d.clickGlyph(paragraph(wrapId(i)),1);
  await ctx.mouseClick('.document-ribbon:not([hidden]) [aria-label="段落设置"]');
  await d.observe(d.modal);
  if(values.rightIndent!==undefined)await d.fill('rightIndentUnit','pt');
  await ctx.mouseClick(d.modal+' [role=tab][aria-label="换行和分页"]');
  for(const [key,value]of Object.entries(values))await d.fill(key,value);
  await ctx.shot(label+'-options');
  await d.submit();
}});
function wrapSample(ctx,name,key){
  const evaluate=expr=>ctx.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,120))])':expr);
  return sample({...ctx,evaluate},name,key);
}
async function wrapState(ctx,api,label,texts){
  const {d,test,capture}=api,state=[];
  await test.pages('layout-'+label);
  for(const [i,text]of texts.entries()){
    const id=wrapId(i),p=await test.read({scope:'paragraph',id});
    const view=await ctx.until(()=>ctx.evaluate('('+measureLineBreaks+')('+JSON.stringify(paragraph(id))+')'),label+' '+id);
    assert.equal(p.text,text);assert.equal(view.rows.map(r=>r.text).join(''),text);
    state.push({view,lines:view.rows.map(r=>r.text),format:p.paragraphFormat});
  }
  await capture(label,{state});
  if(!label.endsWith('-undo')&&!label.endsWith('-redo')){
    const copies=[];
    for(const [i,text]of texts.entries()){
      copies.push(await copy(ctx,d,wrapId(i),text,0,text.length,i%2===0));
      if(text.length>=7)copies.push(await copy(ctx,d,wrapId(i),text,2,7,i%2!==0));
    }
    await capture(label+'-selection',{copies});
  }
  return state;
}

export async function checkLatinWords(ctx){
  const api=wrapSample(ctx,bidirectionalFiles[0],'latin-words'),{d,test,start}=api;
  const texts=['A River Laboratory','B River Laboratory','C River Laboratory',
    'Order medium-size Air\u00a0Sea internationalizationcharacteristics'];
  test.prepare(pageWith(texts.map((text,i)=>wrapParagraph(i,text,110,['','<w:wordWrap/>','<w:wordWrap w:val="0"/>',
    '<w:suppressAutoHyphens/><w:wordWrap/>'][i],true))));
  await start();await ctx.resize(1740,960);await ctx.mouseClick('.document-ribbon:not([hidden]) [data-office-tab=home]');
  const observations=[];
  const xml=await exercise(ctx,api,[
    viaDialog(ctx,d,'character-break',1,{wordWrap:true}),
    viaDialog(ctx,d,'whole-word',2,{wordWrap:false}),
    viaDialog(ctx,d,'narrow',3,{rightIndent:276}),
    viaDialog(ctx,d,'hyphenate',3,{suppressAutoHyphens:false}),
    viaDialog(ctx,d,'wide',3,{rightIndent:212}),
    viaDialog(ctx,d,'suppress',3,{suppressAutoHyphens:true}),
  ],async(label,depth)=>{
    const state=await wrapState(ctx,api,label,texts);
    observations[depth]=state[3];
    for(let i=0;i<3;i++){
      const split=i===1&&depth>=1||i===2&&depth<2;
      assert.equal(state[i].format.wordWrap,i?split:undefined);
      assert.deepEqual(state[i].lines,split?[texts[i].slice(0,15),texts[i].slice(15)]:[texts[i].slice(0,8),texts[i].slice(8)]);
    }
    const {format,view,lines}=state[3];
    assert.equal(format.suppressAutoHyphens,depth<4||depth>5);
    assert.equal(view.hyphens,format.suppressAutoHyphens?'manual':'auto');
    assert.ok(lines.some(line=>line.includes('Air\u00a0Sea')));
    assert.ok(view.rows.every(row=>row.right<=view.width+10));
    return state;
  });
  assert.match(xml,/<w:wordWrap w:val="0"\s*\/>/u);
  assert.ok(observations[0].lines.some(line=>line.endsWith('medium-')));
  assert.ok(observations[3].lines.some(line=>line.startsWith('medium-size')));
  assert.notDeepEqual(observations[3].lines,observations[4].lines);
  assert.notDeepEqual(observations[5].lines,observations[6].lines);
  assert.notDeepEqual(observations[3].lines,observations[6].lines);
  ctx.passed('FL-05');
}

export async function checkCjkBoundary(ctx){
  const api=wrapSample(ctx,kinsokuFiles[0],'chinese-boundaries'),{d,test,start}=api;
  const texts=['甲乙丙丁。戊己庚辛','甲乙丙丁）戊己庚辛','（甲乙丙）戊己','中A文7字'];
  const strict='<w:kinsoku/><w:overflowPunct w:val="0"/><w:topLinePunct w:val="0"/>';
  test.prepare(pageWith(texts.map((text,i)=>wrapParagraph(i,text,i===3?126:51,i===3?'':strict))));
  await start();await ctx.resize(1740,960);await ctx.mouseClick('.document-ribbon:not([hidden]) [data-office-tab=home]');
  const log=[];
  await exercise(ctx,api,[
    viaDialog(ctx,d,'period-overflow',0,{overflowPunctuation:true}),
    viaDialog(ctx,d,'bracket-overflow',1,{overflowPunctuation:true}),
    viaDialog(ctx,d,'loose',1,{kinsoku:false,overflowPunctuation:false}),
    viaDialog(ctx,d,'compress',2,{topLinePunctuation:true}),
    viaDialog(ctx,d,'no-latin',3,{autoSpaceEastAsianLatin:false}),
    viaDialog(ctx,d,'no-figures',3,{autoSpaceEastAsianNumber:false}),
    viaDialog(ctx,d,'spacing',3,{autoSpaceEastAsianLatin:true,autoSpaceEastAsianNumber:true}),
  ],async(label,depth)=>{
    const state=await wrapState(ctx,api,label,texts);
    log[depth]=state;
    for(const i of [0,1]){
      const {lines,view,format}=state[i];
      const hangs=i?depth===2:depth>=1;
      assert.equal(format.overflowPunctuation,hangs);
      assert.equal(view.hanging,hangs);assert.equal(view.lineBreak,i&&depth>=3?'loose':'strict');
      if(hangs){
        assert.equal(lines[0],texts[i].slice(0,5));assert.ok(view.rows[0].right>view.width);
        assert.equal(lines[1][0],'戊');
      }else if(!i||depth<3)assert.deepEqual(lines,['甲乙丙',texts[i].slice(3,7),'庚辛']);
      else assert.equal(lines[1][0],'）');
    }
    assert.equal(state[2].view.trim,depth<4?'space-all':'trim-start');
    return state;
  });
  const width=(depth,i)=>log[depth][i].view.rows[0].right;
  const shift=log[0][2].view.rows[0].starts[1]-log[4][2].view.rows[0].starts[1];
  assert.ok(Math.abs(shift-8)<.5,String(shift));
  assert.ok(width(5,3)<width(0,3)&&width(6,3)<width(5,3));assert.equal(width(7,3),width(0,3));
  ctx.passed('FL-04','UI-T092');
}
