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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';
import {collectDownloads} from './check-docx-theme-print-desktop.mjs';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const lineFiles=['docx-09-section-paper-settings.docx'];
export const frameFiles=['docx-17-paragraph-surfaces-and-tabs.docx'];
export const flagFiles=['docx-80-legacy-layout-register.docx'];
export const formulaFiles=['docx-33-reservoir-flow-equations.docx'];
const paper='.document-body .office-page[data-document-page]';
const id=k=>'word:para:'+(14000000+k);
const page=(height,extra='',width=8700)=>'<w:sectPr><w:pgSz w:w="'+width+'" w:h="'+height+'"/>'+
  '<w:pgMar w:left="960" w:right="960" w:top="600" w:bottom="600" w:header="180" w:footer="180" w:gutter="0"/>'+extra+'</w:sectPr>';
const paragraph=(n,extra='',text='line '+n,style='')=>'<w:p w14:paraId="'+(14000000+n)+'"><w:pPr><w:snapToGrid w:val="0"/>'+
  '<w:spacing w:line="400" w:lineRule="exact" w:before="0" w:after="0"/>'+extra+'</w:pPr><w:r>'+style+'<w:t>'+text+'</w:t></w:r></w:p>';
const replace=(xml,body)=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
const settle=c=>c.evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
const inspect=async(c,fn,root=paper)=>{
  await settle(c);
  return c.evaluate('('+fn.toString()+')('+JSON.stringify(root)+')');
};
async function preview(c,fn){
  await c.mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  const root='.word-print-sheets .word-print-paper';
  await c.until(()=>c.evaluate('Boolean(document.querySelector('+JSON.stringify(root+' p')+'))'),'print tree');
  const rows=await inspect(c,fn,root);
  await c.shot('print-surface');
  await c.evaluate('document.querySelector("dialog.word-print-preview[open]").close()');
  return rows;
}

function rails(selector){
  return Array.from(document.querySelectorAll(selector),sheet=>({
    lines:Array.from(sheet.querySelectorAll('[data-word-line-number]'),el=>Number(el.dataset.wordLineNumber)),
    frame:sheet.querySelector('[data-word-page-border]')?.dataset.wordPageBorder??null,
    labels:Array.from(sheet.querySelectorAll('p[data-paragraph]'),el=>el.textContent),
    width:Array.from(sheet.querySelectorAll('p[data-paragraph]'),el=>Math.round(parseFloat(getComputedStyle(el).width))),
  }));
}
export async function checkMargins(c){
  const t=probe(c,lineFiles[0]),{history}=localDocxDriver(c);
  const section=display=>page(5600,'<w:pgBorders w:offsetFrom="page" w:display="'+display+'">'+
    '<w:top w:val="single" w:sz="18" w:space="10" w:color="C9251C"/></w:pgBorders>'+
    '<w:lnNumType w:countBy="1" w:start="0" w:restart="continuous" w:distance="200"/>');
  t.prepare(xml=>replace(xml,Array.from({length:12},(_,i)=>paragraph(i,
    (i===8?'<w:pageBreakBefore/>':'')+(i===4?section('firstPage'):''))).join('')+section('notFirstPage')));
  await t.open();
  const read=async(count,label)=>{
    const result=await c.until(async()=>{
      const rows=await inspect(c,rails);
      if(rows.flatMap(p=>p.lines).length===count)return rows;
    },'line sequence '+label);
    t.report(label,result);
    assert.deepEqual(result.flatMap(p=>p.lines),Array.from({length:count},(_,i)=>i+1));
    assert.equal(new Set(result.flatMap(p=>p.width)).size,1);
    return result;
  };
  const before=await read(12,'before');
  assert.deepEqual(before.map(p=>p.frame),['page',null,'page']);
  await t.edit({kind:'document.batch',commands:[
    {kind:'word.insertParagraph',afterParagraphId:id(1),text:'additional line'},
    {kind:'word.setParagraphFormat',paragraphId:id(3),paragraphFormat:{pageBreakBefore:true}}]});
  const changed=await read(13,'after');
  assert.deepEqual(changed.map(p=>p.frame),['page',null,null,'page']);
  assert.equal(changed[0].width[0],before[0].width[0]);
  await c.shot('continuous-lines');
  await history('撤销');assert.deepEqual(await read(12,'undo'),before);
  await history('重做');assert.deepEqual(await read(13,'redo'),changed);
  await t.reopen();assert.deepEqual(await read(13,'reopen'),changed);
  c.passed('DOCX-K-140');
}
function frames(selector){
  return Array.from(document.querySelectorAll(selector),page=>{
    const nodes=Array.from(page.querySelectorAll('p[data-word-borders]'));
    return nodes.map((p,i)=>{
      const dom=p.getBoundingClientRect();
      const style=getComputedStyle(p);
      return {edges:Array.from(p.querySelectorAll('[data-word-border-edge]'),e=>e.dataset.wordBorderEdge).sort(),
        next:i+1<nodes.length?Math.round(nodes[i+1].getBoundingClientRect().top-dom.bottom):null,
        width:parseFloat(style.width),height:parseFloat(style.height),fill:style.backgroundColor,
        overlays:p.querySelectorAll('[data-word-selection],.word-selection,.word-caret').length};
    });
  });
}
export async function checkFrames(c){
  const t=probe(c,frameFiles[0]);
  const border='<w:pBdr>'+['top','bottom','left','right','between'].map(key=>'<w:'+key+
    ' w:val="single" w:sz="'+(key==='between'?6:16)+'" w:color="26378E" w:space="2"/>').join('')+'</w:pBdr>'+
    '<w:shd w:val="clear" w:fill="D1EAFF"/>';
  t.prepare(xml=>replace(xml,Array.from({length:12},(_,i)=>paragraph(i,border).replace('w:after="0"','w:after="100"')).join('')+page(4800)));
  await t.open();
  const before=await inspect(c,frames);
  t.report('continuous-frames',before);
  assert.ok(before.length>=2);
  assert.equal(before.flat().length,12);
  for(const nodes of before)for(const [i,p] of nodes.entries()){
    assert.equal(p.fill,'rgb(209, 234, 255)');
    if(i+1<nodes.length)assert.equal(p.next,0);
    assert.deepEqual(p.edges,['left','right',...(i?[]:['top']),i+1<nodes.length?'between':'bottom'].sort());
  }
  await c.evaluate('getSelection().selectAllChildren(document.querySelector(".document-body p[data-word-borders]"));true');
  await c.shot('paragraph-fill');
  const printed=await preview(c,frames);
  t.report('output-frames',printed);
  assert.deepEqual(printed,before);
  c.passed('DOCX-K-127');
}
export async function checkFormula(c){
  const t=probe(c,formulaFiles[0]),{history}=localDocxDriver(c);
  const fraction='<m:oMath><m:f><m:num><m:r><m:t>3</m:t></m:r></m:num><m:den><m:r><m:t>5</m:t></m:r></m:den></m:f></m:oMath>';
  const standalone='<m:oMathPara><m:oMath><m:r><m:t>⨅'+('sinθ+⨄x').repeat(38)+'</m:t></m:r></m:oMath></m:oMathPara>';
  t.prepare(xml=>replace(xml,paragraph(0).replace('</w:p>',fraction+'</w:p>')+'<w:p w14:paraId="14000001">'+standalone+'</w:p>'+paragraph(2)+page(11000)));
  await t.open();
  const capture=async()=>{
    const result=await inspect(c,root=>Array.from(document.querySelectorAll(root+' math'),m=>({
      text:m.textContent,height:m.getBoundingClientRect().height,width:m.getBoundingClientRect().width,
      overflow:m.closest('p').hasAttribute('data-word-equation-overflow'),fraction:Boolean(m.querySelector('mfrac'))})));
    return result;
  };
  const before=await capture();
  t.report('formula-geometry',before);
  assert.equal(before.length,2);assert.ok(before[0].fraction);assert.ok(before[1].overflow);
  const pages=await t.pages('formula-overflow');
  assert.match(JSON.stringify(pages),/equation-overflow/u);
  await c.shot('formula-overflow');
  await t.edit({kind:'word.editTextSelection',paragraphId:id(2),startOffset:0,endOffset:0,text:'check'});
  const check=async has=>c.until(()=>c.evaluate('document.querySelector(".document-body").textContent.includes("check")==='+has),'formula edit');
  await check(true);await history('撤销');await check(false);await history('重做');await check(true);
  await t.reopen();
  const after=await capture();
  t.report('formula-cold',after);
  assert.deepEqual(after,before);
  c.passed('DOCX-K-173');
}

export async function checkCompatibility(c){
  const t=probe(c,flagFiles[0]);
  const file=join(c.project,flagFiles[0]),settings='word/settings.xml';
  const original=unzipSync(readFileSync(file));
  const flags=['noLeading','spacingInWholePoints','lineWrapLikeWord6','useWord97LineBreakRules','applyBreakingRules',
    'doNotWrapTextWithPunct','doNotUseEastAsianBreakRules','adjustLineHeightInTable','usePrinterMetrics'];
  const blocks=Array.from({length:8},(_,i)=>paragraph(i,'',i%2?'local-AZ123456789'.repeat(7):'上海，排版校样。（第九节）門'.repeat(5))
    .replace('w:line="400" w:lineRule="exact"','w:line="271" w:lineRule="auto"')).join('');
  const table='<w:tbl><w:tblGrid><w:gridCol w:w="3800"/></w:tblGrid><w:tr><w:tc>'+paragraph(8,'','Table height').replace('w:lineRule="exact"','w:lineRule="auto"')+'</w:tc></w:tr></w:tbl>';
  const main='word/document.xml';
  original[main]=strToU8(replace(strFromU8(original[main]),table+blocks.replace('w:line="271" w:lineRule="auto"','')+page(4300)).replace(/ w14:paraId="\d+"/gu,''));
  const snapshot=async()=>inspect(c,root=>Array.from(document.querySelectorAll(root),page=>Array.from(page.querySelectorAll('p[data-paragraph]'),p=>{
    const style=getComputedStyle(p),lines=[],range=new Range(),iter=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let last=-1;
    for(let t=iter.nextNode();t;t=iter.nextNode())for(let i=0;i<t.length;i++){
      range.setStart(t,i);range.setEnd(t,i+1);
      const y=Math.round(range.getBoundingClientRect().top);
      if(y!==last){lines.push('');last=y}
      lines[lines.length-1]+=t.data[i];
    }
    return {id:p.dataset.paragraph,lines,leading:style.lineHeight,break:style.lineBreak,overflow:style.overflowWrap};
  })));
  const results={};
  for(const name of ['base',...flags]){
    let xml=strFromU8(original[settings]);
    for(const key of flags)xml=xml.replace(new RegExp('<w:'+key+'\\b[^>]*/>','u'),'<w:'+key+' w:val="'+Number(name===key)+'"/>');
    writeFileSync(file,zipSync({...original,[settings]:strToU8(xml)}));
    if(name==='base')await c.openOffice(flagFiles[0],paper);
    else await c.reopenSavedOffice(flagFiles[0],paper);
    const view=await snapshot();
    const changed=view.flatMap((row,page)=>row.flatMap((entry,i)=>{
      if(name==='base'||JSON.stringify(entry)===JSON.stringify(results.base.view[page]?.[i]))return [];
      return [{page:page+1,id:entry.id,lines:entry.lines.length}];
    }));
    results[name]={changed,view};
    t.report('legacy-flag-effects',results);
    if(name==='base')await c.shot('base-compatibility');
  }
  assert.ok(results.noLeading.changed.length);
  assert.ok(results.adjustLineHeightInTable.changed.length);
  assert.ok(results.lineWrapLikeWord6.changed.length);
  assert.deepEqual(results.usePrinterMetrics.view,results.base.view);
  await c.shot('printer-independent-layout');
  c.passed('DOCX-K-129');
}

export const clipFiles=['docx-46-cedar-well-clipboard-source.docx','docx-46-cedar-well-input-clipboard.docx'];
export const chainFiles=['docx-71-spillway-textbox-dispatch.docx'];
export const orderFiles=['docx-29-gate-signal-handoff-accessible-order.docx','docx-29-independent-id-order-variant.docx'];
const paragraphNode=id=>paper+' p[data-paragraph="'+id+'"]';
const mouse=(c,type,point,buttons)=>c.call('Input.dispatchMouseEvent',{type,...point,buttons,button:'left',clickCount:1});
async function point(c,id,n){
  return c.evaluate('('+function(selector,n){
    const p=document.querySelector(selector),it=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    while(it.nextNode()){
      const t=it.currentNode;
      if(t.parentElement.closest('[aria-hidden=true],button'))continue;
      if(n>t.length){n-=t.length;continue}
      const range=new Range();
      range.setStart(t,n);range.collapse(true);
      const r=range.getBoundingClientRect();
      return {x:r.left+.1,y:r.top+r.height/2};
    }
  }.toString()+')('+JSON.stringify(paragraphNode(id))+','+n+')');
}
export async function checkTransfer(c){
  const {select,history,word,clickGlyph}=localDocxDriver(c);
  const t=probe(c,clipFiles[0]);
  t.prepare(xml=>replace(xml,['A bridge','Intake source','Gate caption','Closing paragraph']
    .map((text,i)=>paragraph(i,'',text)).join('')+page(13800)));
  await t.open();
  const [dest,a,b,last]=(await word()).blocks;
  await t.edit({kind:'word.insertBookmark',name:'Movable',startParagraphId:a.id,startOffset:0,endParagraphId:b.id,endOffset:b.text.length});
  const order=async expected=>c.until(async()=>{
    const w=await word();
    const ids=w.blocks.map(b=>b.id);
    if(expected.some((e,i)=>e!==ids[i]))return;
    const mark=w.bookmarks.find(m=>m.name==='Movable');
    assert.equal(mark.startParagraphId,a.id);assert.equal(mark.endParagraphId,b.id);
    return ids;
  },'preserve native paragraph order '+expected.join(','));
  await order([dest.id,a.id,b.id,last.id]);
  const drag=async(target,offset,expected)=>{
    await settle(c);
    await select(paragraphNode(a.id),paragraphNode(b.id),0,b.text.length,true);
    const from=await point(c,a.id,5),to=await point(c,target,offset);
    for(const [event,pos,buttons] of [['mouseMoved',from,0],['mousePressed',from,1],['mouseMoved',{...from,y:from.y+9},1],['mouseMoved',to,1]])await mouse(c,event,pos,buttons);
    await c.until(()=>c.evaluate('document.querySelector(".document-body").dataset.wordTextDragging==="move"'),'bookmark drop indicator');
    await c.shot('drag-'+offset);await mouse(c,'mouseReleased',to,0);
    return order(expected);
  };
  const forward=await drag(dest.id,0,[a.id,b.id,dest.id,last.id]);
  const backward=await drag(last.id,last.text.length,[dest.id,last.id,a.id,b.id]);
  await history('撤销');await order(forward);
  await history('重做');await order(backward);
  const name='docx-72-berth-route.png';
  const bytes=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx',name));
  await t.edit({kind:'document.batch',commands:[
    {kind:'word.editTextSelection',paragraphId:last.id,startOffset:0,endOffset:last.text.length,
      runs:[{text:last.text,href:'https://example.org/cedar',format:{bold:true}}],styleMode:'source'},
    {kind:'word.editList',action:'set',listType:'number',scope:'selected',startParagraphId:a.id,endParagraphId:b.id},
    {kind:'word.pasteTable',afterParagraphId:last.id,text:'Gate\tName\n3\tWater'},
    {kind:'word.insertImage',paragraphId:a.id,offset:2,width:22,height:18,fileName:name,mimeType:'image/png',base64:bytes.toString('base64')},
  ]});
  await c.until(()=>c.evaluate('!!document.querySelector(".document-body table")'),'mixed selection');
  await select(paragraphNode(last.id),paragraphNode(b.id),0,b.text.length);
  const clip=await c.evaluate('(()=>{const d=new DataTransfer();document.querySelector(".document-body").dispatchEvent(new ClipboardEvent("copy",{bubbles:true,cancelable:true,clipboardData:d}));return {plain:d.getData("text/plain"),html:d.getData("text/html")}})()');
  assert.match(clip.html,/data-mokrew-clip/u);
  t.report('transfer',{forward,backward,plain:clip.plain});
  await c.saveDocument();
  await c.toggleMax(false);
  const target=probe(c,clipFiles[1]);await target.open();
  const initial=await word(),p=initial.blocks[0],owner=paragraphNode(p.id);
  await clickGlyph(owner,2);
  await select(owner,owner,0,p.text.length);
  await c.evaluate('('+function(clip){
    const d=new DataTransfer();d.setData('text/plain',clip.plain);d.setData('text/html',clip.html);
    document.querySelector('.document-body').dispatchEvent(new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:d}));
  }.toString()+')('+JSON.stringify(clip)+')');
  const pasted=async()=>c.until(async()=>{
    const w=await word();
    if(!w.blocks.some(b=>b.type==='table'))return;
    assert.ok(w.blocks.some(p=>p.runs?.some(r=>r.href==='https://example.org/cedar')));
    assert.ok(w.blocks.some(p=>p.runs?.some(r=>r.image)));
    assert.ok(w.blocks.some(p=>p.numberingId));
    assert.ok(w.bookmarks.some(m=>m.name==='Movable'));
    return true;
  },'mixed content on paper');
  await pasted();await c.shot('mixed-clipboard');
  await history('撤销');await c.until(async()=>(await word()).blocks.length===initial.blocks.length,'rollback entire fragment');
  await history('重做');await pasted();
  await target.reopen();await pasted();
  c.passed('DOCX-K-104','DOCX-K-105');
}

export async function checkChain(c){
  const t=probe(c,chainFiles[0]),{word,history,select,press}=localDocxDriver(c);
  await t.open();
  const box=w=>w.blocks.find(b=>b.drawingId==='71').box;
  const contents=async()=>box(await word()).paragraphs.map(p=>p.text);
  const before=await contents();
  const value='Linked story extension';
  const head={kind:'word.editTextBoxParagraph',drawingId:'71',paragraphIndex:0,startOffset:0,endOffset:0};
  await t.edit({kind:'document.batch',commands:[
    {kind:'word.setTextBoxText',drawingId:'73',text:''},
    {kind:'word.linkTextBoxes',drawingId:'71',targetDrawingId:'73'},
    {kind:'word.setImageProperties',drawingId:'72',height:30},
    {...head,split:true,text:''},{...head,text:value},
  ]});
  const expected=[value,...before];
  const visible=()=>c.evaluate('Array.from(document.querySelectorAll(\'.document-body [data-text-box-story="7"]\'),box=>Array.from(box.querySelectorAll("[data-word-box-paragraph]"),p=>({index:Number(p.dataset.wordBoxParagraph),from:Number(p.dataset.wordBoxStart),end:Number(p.dataset.wordBoxEnd),text:p.textContent,id:p.dataset.paragraph})))');
  const original=async()=>c.until(async()=>JSON.stringify(await contents())===JSON.stringify(expected),'logical story');
  await original();
  const frames=await c.until(async()=>{const v=await visible();if(v.length===3)return v},'three rendered frames');
  t.report('chain',frames);
  assert.ok(frames.every(frame=>frame.length>0));
  const joined=expected.map(()=>''),flat=frames.flat();
  for(const p of flat){assert.equal(joined[p.index].length,p.from);joined[p.index]+=p.text;assert.equal(joined[p.index].length,p.end)}
  assert.deepEqual(joined,expected);
  const matches=async query=>(await t.read({scope:'search',storyId:'*',query})).items
    .filter(hit=>hit.storyId==='word:story:body:text-box:thread:7');
  const hits=[];
  for(const query of expected){
    const found=await matches(query);
    assert.equal(found.length,1,query);
    hits.push(found[0]);
  }
  assert.equal(new Set(hits.map(h=>h.paragraphId)).size,expected.length);
  t.report('chain-search',hits);
  await c.shot('linked-frames');
  const start=frames[0][0],end=frames[2][0];
  const selector=p=>'.document-body [data-paragraph="'+p.id+'"][data-word-box-start="'+p.from+'"]';
  await select(selector(start),selector(end),3,4);
  await press('Backspace','Backspace',8);
  const after=[value.slice(0,3)+expected[end.index].slice(end.from+4),...expected.slice(end.index+1)];
  const read=async()=>c.until(async()=>JSON.stringify(await contents())===JSON.stringify(after),'cross-frame deletion');
  await read();await history('撤销');await original();await history('重做');await read();
  await t.reopen();await read();
  assert.equal((await matches(value)).length,0);
  assert.equal((await matches(after[0])).length,1);
  c.passed('DOCX-K-163');
}

export async function checkSpoken(c){
  const {word,select,clickGlyph}=localDocxDriver(c);
  const orders=[];
  for(const [i,file] of orderFiles.entries()){
    const t=probe(c,file);await t.open();
    const rows=[];let offset=0;
    for(;;){
      const query=await t.read({scope:'readingOrder',offset,limit:100});
      rows.push(...query.items);
      if(!query.nextOffset)break;
      offset=query.nextOffset;
    }
    const plain=rows.map(r=>[r.role,r.text??'',r.headerIds?.length??0]);
    assert.ok(rows.some(r=>r.headerIds?.length>=2));orders.push(plain);
    const p=(await word()).blocks[0],n=paragraphNode(p.id);
    await clickGlyph(n,2);
    await select(n,n,2,14,true);
    const pos=await point(c,p.id,5);
    // Capture the exact local speech request without changing system audio.
    await c.evaluate('(()=>{window.__spoken=[];const synth=speechSynthesis;Object.defineProperties(synth,{getVoices:{value:()=>[{localService:false,lang:"en-US"},{localService:true,lang:"en-US"}],configurable:true},speak:{value:u=>{__spoken.push([u.text,u.voice.localService]);u.onend?.()},configurable:true}});Object.defineProperty(window,"SpeechSynthesisUtterance",{value:class {constructor(text){this.text=text}},configurable:true})})()');
    await c.evaluate('getSelection().focusNode.parentElement.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true,clientX:'+pos.x+',clientY:'+pos.y+'}))');
    await c.until(()=>c.evaluate('Array.from(document.querySelectorAll("button")).some(b=>b.textContent.includes("朗读所选文字"))'),'read selection menu');
    await c.shot('read-order-'+i);
    await c.evaluate('Array.from(document.querySelectorAll("button")).find(b=>b.textContent.includes("朗读所选文字")).click()');
    const request=await c.until(()=>c.evaluate('window.__spoken[0]'),'capture selected speech');
    assert.deepEqual(request,[p.text.slice(2,14),true]);
    t.report('logical-order-'+i,{plain,request});
    await c.toggleMax(false);
  }
  assert.deepEqual(orders[0],orders[1]);
  c.passed('DOCX-K-229');
}

export const edgeFiles=['docx-73-south-reach-cell-border-priorities.docx'];
function cellEdges(selector){
  // Blink quantizes CSS border widths at the display zoom. Inspect the
  // actual print nodes at 100% and restore their preview scale immediately.
  const sheets=Array.from(document.querySelectorAll('.word-print-sheets > .word-print-sheet'),sheet=>[sheet,sheet.style.zoom]);
  for(const [el] of sheets)el.style.zoom='1';
  try{return Array.from(document.querySelectorAll(selector),p=>Array.from(p.querySelectorAll('table.grid-table'),table=>({
    name:table.getAttribute('aria-label'),
    frame:[getComputedStyle(table).borderLeftColor,getComputedStyle(table).borderTopStyle,getComputedStyle(table).borderRightWidth],
    rows:Array.from(table.rows,row=>Array.from(row.cells,cell=>{
      const style=getComputedStyle(cell);
      return ['Top','Right','Bottom','Left'].map(side=>[style['border'+side+'Style'],style['border'+side+'Color'],style['border'+side+'Width']]);
    })),
  })))}finally{for(const [el,value] of sheets)el.style.zoom=value}
}
export async function checkEdges(c){
  const t=probe(c,edgeFiles[0]),{word,history}=localDocxDriver(c);
  t.prepare(xml=>{
    const row='<w:tr>'+['West','North','East'].map(label=>'<w:tc><w:p><w:r><w:t>'+label+'</w:t></w:r></w:p></w:tc>').join('')+'</w:tr>';
    return xml.replace('</w:tbl>',row.repeat(48)+'</w:tbl>');
  });
  await t.open();
  const [table,merged]=(await word()).blocks.filter(b=>b.type==='table');
  const read=()=>inspect(c,cellEdges);
  const before=await read();t.report('initial-edges',before);
  const update=(kind,obj)=>({kind:'word.'+kind,tableId:table.id,...obj});
  const patch=(table,cell,borders)=>({kind:'word.patchTableCellBorders',tableId:table.id,cellId:cell.id,borders});
  const side={color:'#7D2291',style:'double',size:6},inside={color:'#1C8549',style:'dashed',size:3};
  const outside={color:'#991122',style:'single',size:4};
  await t.edit({kind:'document.batch',commands:[
    patch(table,table.rows[0].cells[0],{right:side}),
    patch(merged,merged.rows[1].cells[1],{top:side}),
    update('setTableBorderEdge',{edge:'insideHorizontal',border:inside}),
    update('setTableBorderEdge',{edge:'insideVertical',border:inside}),
    update('setTableOuterBorders',{border:outside}),
  ]});
  const changed=await c.until(async()=>{const data=await read();if(JSON.stringify(data).includes('125, 34, 145'))return data},'new edge priority');
  t.report('edited-edges',changed);
  const [first,next]=changed.flat(),row=first.rows[0];
  assert.deepEqual(row[0][1],row[1][3]);assert.deepEqual(row[0][1].slice(0,2),['double','rgb(125, 34, 145)']);
  assert.equal(first.frame[0],'rgb(153, 17, 34)');
  assert.equal(first.frame[0],next.frame[0]);
  assert.deepEqual(next.rows[1][0][1],next.rows[1][1][3]);
  assert.deepEqual(next.rows[1][0][1].slice(0,2),['dashed','rgb(28, 133, 73)']);
  const merge=changed.flat().find(t=>t.name===merged.caption);
  assert.equal(merge.rows[1][1][0][1],'rgb(125, 34, 145)');
  await c.shot('shared-edges');
  const output=await preview(c,cellEdges);
  t.report('output-edges',output);assert.deepEqual(output,changed);
  const seen=expected=>c.until(async()=>JSON.stringify(await read())===JSON.stringify(expected),'table geometry');
  await history('撤销');await seen(before);await history('重做');await seen(changed);
  await t.reopen();await seen(changed);c.passed('DOCX-K-151');
}
function verticalInk(root){
  return Array.from(document.querySelectorAll(root+' .word-vertical-cell p,'+root+' [data-text-box-story="9"] .word-text-box-paragraph'),p=>{
    const digit=p.querySelector('[data-word-east-vertical]'),guide=p.querySelector('rt');
    return {mode:getComputedStyle(p).writingMode,combined:digit&&getComputedStyle(digit).writingMode,
      base:p.textContent.replace(guide?.textContent??'',''),guide:guide?.textContent};
  });
}
export async function checkVertical(c){
  const t=probe(c,chainFiles[0]),{word,history}=localDocxDriver(c);
  const body='<w:r><w:rPr><w:eastAsianLayout w:vert="1"/></w:rPr><w:t>12</w:t></w:r><w:r><w:t>，水</w:t></w:r>';
  t.prepare(xml=>xml.replace('<w:r><w:t>Watcher</w:t></w:r>',body).replace('vert="vert270"','vert="eaVert"')
    .replace('<w:body>','<w:body><w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2400"/></w:trPr>'+
      '<w:tc><w:tcPr><w:textDirection w:val="tbRlV"/></w:tcPr><w:p>'+body+'</w:p></w:tc></w:tr></w:tbl>'));
  await t.open();
  const paragraphId=(await word()).blocks.find(p=>p.type==='table').rows[0].cells[0].blocks[0].id;
  const box={kind:'word.editTextBoxParagraph',drawingId:'73',paragraphIndex:0};
  const cell={kind:'word.editTextSelection',paragraphId};
  const replace={startOffset:1,endOffset:2,text:'7'};
  const guide={startOffset:3,endOffset:4,guide:'shuǐ',language:'zh-CN',baseFontSize:11,fontSize:6};
  const read=()=>inspect(c,verticalInk);
  const before=await read();
  t.report('vertical-before',before);
  await t.edit({kind:'document.batch',commands:[{...cell,...replace},{...box,...replace},
    {...cell,kind:'word.setPhoneticGuide',...guide},{...box,...guide}]});
  const after=await c.until(async()=>{const data=await read();if(data.some(r=>r.guide))return data},'vertical ruby');
  t.report('vertical-edited',after);assert.equal(after.length,2);
  for(const value of after){
    assert.equal(value.mode,'vertical-rl');assert.equal(value.guide,'shuǐ');assert.equal(value.base,'17，水');
    assert.equal(value.combined,'horizontal-tb');
  }
  const hits=await c.evaluate('('+function(){
    return ['.word-vertical-cell p','[data-text-box-story="9"] .word-text-box-paragraph'].map(sel=>{
      const p=document.querySelector('.document-body '+sel);
      p.scrollIntoView({block:'center',inline:'nearest',behavior:'instant'});
      const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      const chars=[];
      while(walker.nextNode()){
        const n=walker.currentNode;
        if(n.parentElement.closest('rt'))continue;
        for(let i=0;i<n.length;i++){
          const range=document.createRange();
          range.setStart(n,i);range.setEnd(n,i+1);
          const r=range.getBoundingClientRect(),x=r.x+r.width/2,y=r.y+r.height/2;
          const el=document.elementFromPoint(x,y);
          chars.push({char:range.toString(),x,y,width:r.width,height:r.height,inside:p.contains(el)});
        }
      }
      return chars;
    });
  }.toString()+')()');
  t.report('vertical-hits',hits);
  for(const row of hits){
    assert.equal(row.map(v=>v.char).join(''),'17，水');
    assert.ok(row.every(v=>v.width>0&&v.height>0&&v.inside),JSON.stringify(row));
  }
  const copied=await c.evaluate('('+function(){
    return ['.word-vertical-cell p','[data-text-box-story="9"] .word-text-box-paragraph'].map(sel=>{
      const p=document.querySelector('.document-body '+sel);
      getSelection().selectAllChildren(p);
      const d=new DataTransfer();p.dispatchEvent(new ClipboardEvent('copy',{clipboardData:d,bubbles:true,cancelable:true}));
      return d.getData('text/plain');
    });
  }.toString()+')()');
  t.report('vertical-copied',copied);assert.deepEqual(copied,['17，水','17，水']);
  await c.shot('vertical-ruby');
  assert.deepEqual(await preview(c,verticalInk),after);
  const seen=expected=>c.until(async()=>JSON.stringify(await read())===JSON.stringify(expected),'vertical flow');
  await history('撤销');await seen(before);await history('重做');await seen(after);
  await t.reopen();await seen(after);c.passed('DOCX-K-118');
}

export const compositeFiles=['docx-24-gantry-clearance-anchors.docx'];
function bands(canvas){
  const {width,height}=canvas;
  const data=canvas.getContext('2d').getImageData(0,0,width,height).data;
  const stats={};
  for(let i=0;i<data.length;i+=4){
    const r=data[i],g=data[i+1],b=data[i+2];
    const type=r>245&&g<20&&b<20?'crop':r<25&&g>235&&b<25?'green':
      r>=115&&r<145&&g>=115&&g<145&&b>245?'blue':r>=115&&r<145&&g>=77&&g<102&&b>=105&&b<148?'overlap':
      r>243&&g>165&&g<186&&b<25?'table':r<32&&g<32&&b>85&&b<160?'ink':'other';
    if(type==='other')continue;
    const x=i/4%width/width,y=Math.floor(i/4/width)/height;
    const v=stats[type]??={x:1,y:1,right:0,bottom:0,area:0};
    v.x=Math.min(v.x,x);v.y=Math.min(v.y,y);v.right=Math.max(v.right,x);v.bottom=Math.max(v.bottom,y);
    v.area+=1/(width*height);
  }
  return stats;
}
export async function checkComposite(c){
  const t=probe(c,compositeFiles[0]);
  t.prepare((xml,parts)=>{
    const source=xml.match(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/u)[0];
    const figure=source.replace(/<wp:positionH[\s\S]*?<\/wp:positionV>/u,
      '<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>'+
      '<wp:positionV relativeFrom="page"><wp:posOffset>508000</wp:posOffset></wp:positionV>')
      .replace(/<wp:wrapTight[\s\S]*?<\/wp:wrapTight>/u,'<wp:wrapNone/>');
    const picture=(placement,br)=>'<w:p><w:pPr>'+(br?'<w:pageBreakBefore/>':'')+'</w:pPr><w:r><w:drawing>'+placement+'</w:drawing></w:r></w:p>';
    const table='<w:tbl><w:tblPr><w:tblW w:w="5700" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5700"/></w:tblGrid>'+
      '<w:tr><w:trPr><w:trHeight w:val="1300" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:shd w:fill="FFB000"/></w:tcPr>'+
      '<w:p><w:r><w:rPr><w:b/><w:color w:val="000000"/><w:sz w:val="36"/></w:rPr><w:t>MMMMMMMMMMMM</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const canvas=createCanvas(240,120),ctx=canvas.getContext('2d');
    ctx.fillStyle='#ff0000';ctx.fillRect(0,0,60,120);ctx.fillRect(180,0,60,120);
    ctx.fillStyle='rgba(0,0,255,0.5)';ctx.fillRect(60,0,120,120);
    parts['word/media/image1.png']=canvas.toBuffer('image/png');
    ctx.fillStyle='#00ff00';ctx.fillRect(0,0,240,120);
    parts['word/media/image2.png']=canvas.toBuffer('image/png');
    const first=figure.replace('<a:stretch>','<a:srcRect l="25000" r="25000"/><a:stretch>');
    const second=figure.replace('id="1"','id="2"').replace('r:embed="rId9"','r:embed="'+xml.match(/<a:blip r:embed="(rId\d+)"/gu)[1].split('"')[1]+'"');
    return replace(xml,picture(first,false)+table+picture(second,true)+page(7200,'',8640));
  });
  await t.open();await c.resize(1700,1140);
  const store=(name,value)=>{if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,name),value)};
  const display=[];
  for(let i=1;i<=2;i++){
    const node='.document-body .office-page[data-document-page="'+i+'"]';
    await c.evaluate('document.querySelector('+JSON.stringify(node)+').scrollIntoView({block:"center"})');
    await c.until(()=>c.evaluate('document.querySelector('+JSON.stringify(node+' img')+')?.naturalWidth>0'),'paint image '+i);
    await settle(c);
    const clip=await c.evaluate('(()=>{const {x,y,width,height}=document.querySelector('+JSON.stringify(node)+').getBoundingClientRect();return {x,y,width,height,scale:1}})()');
    const {data}=await c.call('Page.captureScreenshot',{format:'png',clip,captureBeyondViewport:true});
    const raw=Buffer.from(data,'base64');store('paper-'+i+'.png',raw);
    const picture=await loadImage(raw),canvas=createCanvas(picture.width,picture.height);
    canvas.getContext('2d').drawImage(picture,0,0);display.push(bands(canvas));
  }
  await c.shot('second-page-unclipped');
  await c.evaluate('('+collectDownloads.toString()+')()');
  await c.mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  const output='dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled';
  await c.until(()=>c.evaluate('!!document.querySelector('+JSON.stringify(output)+')'),'PDF action');
  await c.mouseClick(output);
  const bytes=Buffer.from(await c.until(()=>c.evaluate('window.docxThemePdf'),'PDF download'),'base64');
  await c.evaluate('window.docxFinishTheme()');store('composite.pdf',bytes);
  const {getDocument}=await import('pdfjs-dist/legacy/build/pdf.mjs');
  const task=getDocument({data:new Uint8Array(bytes),isEvalSupported:false,verbosity:0}),doc=await task.promise;
  const print=[];
  try{
    assert.equal(doc.numPages,2);
    for(let i=1;i<=2;i++){
      const p=await doc.getPage(i),viewport=p.getViewport({scale:2});
      const canvas=createCanvas(viewport.width,viewport.height);
      await p.render({canvas,canvasContext:canvas.getContext('2d'),viewport}).promise;
      print.push(bands(canvas));store('output-'+i+'.png',canvas.toBuffer('image/png'));
    }
  }finally{await task.destroy()}
  t.report('composite',{display,print});
  for(const result of [display,print]){
    assert.ok(!result[0].crop||result[0].crop.area<.0001);
    for(const key of ['blue','overlap','ink','table'])assert.ok(result[0][key]?.area>.0001,key);
    assert.ok(result[1].green?.area>.1);
  }
  for(const [index,key] of [[0,'overlap'],[0,'blue'],[1,'green']])
    for(const k of ['x','y','right','bottom','area'])assert.ok(Math.abs(display[index][key][k]-print[index][key][k])<.012,key+' '+k);
  c.passed('DOCX-K-224');
}

// A tate-chu-yoko cluster and a fraction inside the same table paragraph.
// Use page-relative coordinates in points at any paper/preview zoom.
function mixedCellInk(root){
  const p=document.querySelector(root+' .word-vertical-cell p');
  const frame=p?.closest('.office-page'),digits=p?.querySelector('[data-word-east-vertical]');
  const fraction=p?.querySelector('math mfrac');
  if(!frame||!digits||!fraction)return;
  const page=frame.getBoundingClientRect(),unit=.75*(parseFloat(frame.style.inlineSize)||frame.offsetWidth)/page.width;
  const bounds=box=>[box.left-page.left,box.top-page.top,box.width,box.height].map(v=>Math.round(v*unit*100)/100);
  const range=new Range(),readText=node=>{
    const walker=document.createTreeWalker(node,NodeFilter.SHOW_TEXT),result=[];
    while(walker.nextNode()){
      const run=walker.currentNode;
      if(run.parentElement.closest('button,math'))continue;
      for(let i=0;i<run.length;i++){
        range.setStart(run,i);range.setEnd(run,i+1);
        result.push({text:run.data[i],rect:bounds(range.getBoundingClientRect())});
      }
    }
    return result;
  };
  return {mode:getComputedStyle(p).writingMode,digits:getComputedStyle(digits).writingMode,
    number:digits.textContent,math:getComputedStyle(fraction).writingMode,letters:readText(p),
    terms:[...fraction.children].map(n=>({text:n.textContent,rect:bounds(n.getBoundingClientRect())})),
    fraction:bounds(fraction.getBoundingClientRect()),cell:bounds(p.closest('td,th').getBoundingClientRect())};
}
function verifyMixedCell(view,n){
  assert.deepEqual([view.mode,view.digits,view.math],['vertical-rl','horizontal-tb','horizontal-tb']);
  assert.equal(view.number,'12');
  assert.equal(view.letters.map(l=>l.text).join(''),'12，水点');
  assert.deepEqual(view.terms.map(t=>t.text),['1',n]);
  const [one,two,comma,water,end]=view.letters.map(l=>l.rect),[num,den]=view.terms.map(t=>t.rect);
  assert.ok(one[0]<two[0]&&Math.abs(one[1]-two[1])<.1);
  assert.ok(two[1]<comma[1]&&comma[1]<water[1]&&water[1]<view.fraction[1]&&view.fraction[1]<end[1]);
  assert.ok(num[1]<den[1]&&Math.abs(num[0]-den[0])<1);
  const [x,y,w,h]=view.cell;
  for(const [a,b,c,d] of [one,two,comma,water,num,den,end]){
    assert.ok(c>0&&d>0&&a>=x-.2&&b>=y-.2&&a+c<=x+w+.2&&b+d<=y+h+.2);
  }
}
export async function verticalMath(c){
  const t=probe(c,chainFiles[0]),{word,history}=localDocxDriver(c);
  const digits='<w:r><w:rPr><w:eastAsianLayout w:vert="1"/></w:rPr><w:t>12</w:t></w:r>';
  const formula='<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>3</m:t></m:r></m:den></m:f></m:oMath>';
  const cell=digits+'<w:r><w:t>，水</w:t></w:r>'+formula+'<w:r><w:t>点</w:t></w:r>';
  t.prepare(xml=>xml.replace('<w:body>','<w:body><w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="3000"/></w:trPr>'+
    '<w:tc><w:tcPr><w:textDirection w:val="tbRlV"/></w:tcPr><w:p>'+cell+'</w:p></w:tc></w:tr></w:tbl>'));
  await t.open();
  const current=async()=> (await word()).blocks.find(p=>p.type==='table').rows[0].cells[0].blocks[0];
  const state=async(tag,n)=>{
    await c.until(()=>c.evaluate('document.querySelector(".document-body .word-vertical-cell math mfrac")?.lastElementChild?.textContent==="'+n+'"'),tag);
    const view=await inspect(c,mixedCellInk),p=await current();
    t.report('vertical-math-'+tag,{view,text:p.text,runs:p.runs.map(r=>[r.text,r.math?.ordinal])});
    assert.equal(p.text,'12，水1'+n+'点');assert.equal(p.runs.filter(r=>r.math).length,1);
    verifyMixedCell(view,n);return view;
  };
  const before=await state('before','3');
  await t.edit({kind:'word.editMathSlot',paragraphId:(await current()).id,ordinal:0,path:[0,1,0,0],expected:'3',text:'7'});
  const after=await state('after','7');
  const selected=await c.evaluate('('+function(){
    const span=document.querySelector('.document-body .word-vertical-cell [data-word-east-vertical]');
    span.scrollIntoView({block:'center',behavior:'instant'});
    const pick=new Range();pick.selectNodeContents(span);
    const sel=getSelection();sel.removeAllRanges();sel.addRange(pick);
    const box=pick.getBoundingClientRect();
    const d=new DataTransfer();span.dispatchEvent(new ClipboardEvent('copy',{clipboardData:d,bubbles:true,cancelable:true}));
    return {text:sel.toString(),copy:d.getData('text/plain'),width:box.width,height:box.height,
      inside:[.22,.78].every(x=>span.contains(document.elementFromPoint(box.x+x*box.width,box.y+box.height/2)))};
  }.toString()+')()');
  t.report('vertical-math-selection',selected);
  assert.equal(selected.text,'12');assert.equal(selected.copy,'12');
  assert.ok(selected.width>0&&selected.height>0&&selected.inside);
  await c.shot('vertical-formula-selection');
  const output=await preview(c,mixedCellInk);
  t.report('vertical-math-print',output);verifyMixedCell(output,'7');
  const all=v=>[v.cell,v.fraction,...v.letters.map(g=>g.rect),...v.terms.map(g=>g.rect)].flat();
  all(after).forEach((v,i)=>assert.ok(Math.abs(v-all(output)[i])<.7,'print coordinate '+i));
  await history('撤销');assert.deepEqual(await state('undo','3'),before);
  await history('重做');assert.deepEqual(await state('redo','7'),after);
  await t.reopen();assert.deepEqual(await state('reopened','7'),after);
  await c.shot('vertical-formula-reopened');
  c.passed('FL-08');
}
