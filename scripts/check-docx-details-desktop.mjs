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
import {strToU8,strFromU8} from 'fflate';
import assert from 'node:assert/strict';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {measure,compare} from './check-docx-comparison-desktop.mjs';

export const scaleFixtures=['docx-16-character-formatting.docx','docx-38-intake-typography-log.docx'];
export const decimalFixtures=['docx-17-paragraph-surfaces-and-tabs.docx'];
export const traceFixtures=['docx-04-multilingual-formatting.docx'];
const nextFrame=()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))));
const raf=context=>context.evaluate('('+nextFrame.toString()+')()');

function glyphs(id){
  const p=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
  if(!p)return;
  const origin=p.getBoundingClientRect();
  const range=new Range(),chars=[];
  const iterator=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  for(let t=iterator.nextNode();t;t=iterator.nextNode()){
    const style=getComputedStyle(t.parentElement);
    for(let i=0;i<t.length;i++){
      range.setStart(t,i);range.setEnd(t,i+1);
      const r=range.getBoundingClientRect();
      chars.push({c:t.data[i],x:r.left-origin.left,y:r.top-origin.top,w:r.width,h:r.height,decoration:style.textDecorationLine});
    }
  }
  return {text:p.innerText,chars,scale:p.querySelector('[data-word-scale]')?.dataset.wordScale,
    leaders:[...p.querySelectorAll('[data-word-tab-leader]')].map(t=>t.dataset.wordTabLeader)};
}
const readGeometry=(context,id)=>context.evaluate('('+glyphs.toString()+')('+JSON.stringify(id)+')');
export async function checkScaling(context){
  for(const [i,file] of scaleFixtures.entries()){
    const test=probe(context,file);
    if(i)await context.toggleMax(false);
    await test.open();
    const id=i?'word:para:38100000':'word:para:E0000000';
    const read=()=>readGeometry(context,id);
    const before=await read(),count=i?6:11;
    await test.edit({kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:count,
      format:{scaling:75,position:2,underlineStyle:'single'}});
    const verify=async()=>{
      const current=await context.until(async()=>{const g=await read();return g?.scale==='75'&&g},'scaled text '+file);
      const extent=g=>g.chars[count].x-g.chars[0].x;
      assert.ok(Math.abs(extent(current)-extent(before)*.75)<1,JSON.stringify([extent(before),extent(current)]));
      assert.ok(current.chars[0].y<current.chars[count].y);
      assert.equal(current.text,before.text);
      return current;
    };
    const changed=await verify();
    await context.shot('docx-k115-'+i);
    await test.history('撤销');
    await context.until(async()=>JSON.stringify(await read())===JSON.stringify(before),'original advances');
    await test.history('重做');
    await verify();
    await test.reopen();
    const cold=await verify();
    test.report('k115-'+i,{before,changed,cold});
  }
  context.passed('DOCX-K-115');
}

export async function checkDecimal(context){
  const test=probe(context,decimalFixtures[0]);
  const id='word:para:E0000004';
  await test.open();
  const read=()=>readGeometry(context,id);
  const initial=await read();
  const decimal=g=>g.chars.find(c=>c.c===',').x;
  assert.ok(initial.leaders.includes('dot'));
  const p=await test.read({scope:'paragraph',id});
  const start=p.text.indexOf('3,25');
  assert.ok(start>0);
  await test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:start,endOffset:start+4,text:'874,107'});
  const check=async()=>{
    const result=await context.until(async()=>{const g=await read();return g?.text.includes('874,107')&&g},'updated decimal tab');
    assert.ok(Math.abs(decimal(result)-decimal(initial))<1,JSON.stringify([decimal(result),decimal(initial)]));
    assert.deepEqual(result.leaders,initial.leaders);
    assert.equal((await test.read({scope:'paragraph',id})).text,p.text.replace('3,25','874,107'));
    return result;
  };
  const changed=await check();
  await context.shot('docx-k125-decimal');
  await test.history('撤销');
  await context.until(async()=>JSON.stringify(await read())===JSON.stringify(initial),'original tab');
  await test.history('重做');
  await check();
  await test.reopen();
  test.report('k125',{initial,changed,cold:await check()});
  context.passed('DOCX-K-125');
}

export async function checkLineTrace(context){
  const test=probe(context,traceFixtures[0]);
  await test.open();
  const id='word:para:E0000003';
  const p=await test.read({scope:'paragraph',id});
  const snapshot=async name=>{
    await raf(context);
    const data=await context.evaluate('('+measure.toString()+')()');
    test.report(name,data);
    return data;
  };
  const before=await snapshot('baseline');
  const height=(await readGeometry(context,id)).chars[0].h;
  const command={kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:4,format:{fontSize:18}};
  await test.edit(command);
  const ready=()=>context.until(async()=>{const text=await readGeometry(context,id);return text?.chars[0].h!==height},'font size change');
  await ready();
  const changed=await snapshot('change');
  const original=before.nodes.find(n=>n.id===id);
  const compareLines=packet=>{
    const a=packet.nodes;
    for(const [i,node] of before.nodes.entries()){
      const other=a[i];
      if(!other)return {id:node.id,page:node.page,reason:'removed'};
      const diff=compare({nodes:[node]},{nodes:[other]});
      if(diff)return {...diff,paragraphIndex:i,page:node.page};
    }
    return null;
  };
  assert.ok(original);
  const difference=compareLines(changed);
  assert.equal(difference?.id,id);
  assert.equal(difference.line,0);
  test.report('first-difference',{difference,command,prior:p.runs[0].format});
  await context.shot('docx-k142-change');
  await test.history('撤销');
  await context.until(async()=>{const value=await readGeometry(context,id);return value?.chars[0].h===height},'font size undo');
  const restored=await snapshot('restored');
  assert.equal(compareLines(restored),null);
  assert.equal(restored.nodes.length,before.nodes.length);
  await test.history('重做');
  await ready();
  await test.reopen();
  await ready();
  const cold=await snapshot('reopened');
  assert.equal(compareLines(cold)?.id,id);
  context.passed('DOCX-K-142');
}

import {localDocxDriver} from './check-docx-visual-desktop.mjs';
export const rangeFixtures=traceFixtures;
export const relocateFixtures=['docx-43-east-canal-shift-register.docx'];
export const offscreenFixtures=['docx-08-long-document-breaks.docx'];
const paragraph=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
export async function checkCollected(context){
  const {evaluate,mouseClick,shot,until,passed}=context;
  const test=probe(context,rangeFixtures[0]);
  const {select,observe,status}=localDocxDriver(context);
  test.prepare(xml=>xml.replace('<w:body>','<w:body><w:p w14:paraId="08200001"><w:r><w:t>Start one end</w:t></w:r></w:p>'+
    '<w:p w14:paraId="08200002"><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Start two end</w:t></w:r></w:p>'));
  await test.open();
  await mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="审阅"]');
  const ids=['word:para:08200001','word:para:08200002'];
  const open='.document-ribbon:not([hidden]) button[aria-label="复制选区"]';
  const menu=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']:enabled';
  const contents=()=>Promise.all(ids.map(async id=>(await test.read({scope:'paragraph',id})).text));
  const plain=await contents(),history=(await status()).cursor;
  const collected=()=>evaluate('[...CSS.highlights.get("word-copy-selection")??[]].map(r=>r.toString())');
  for(const i of [1,0]){
    const sel=paragraph(ids[i]);
    assert.equal(await select(sel,sel,6,9,true),i?'two':'one');
    await mouseClick(open);
    await mouseClick(menu('收集当前选区'));
  }
  assert.deepEqual(await collected(),['one','two']);
  await mouseClick(open);
  await mouseClick(menu('替换已收集选区'));
  await observe('.form-popover input');
  await evaluate('(()=>{const q=document.querySelector(".form-popover input");q.value="同值";q.dispatchEvent(new Event("input",{bubbles:true}));q.form.requestSubmit()})()');
  const result=()=>until(async()=>(await contents()).every(t=>t==='Start 同值 end'),'both disjoint ranges replaced');
  await result();
  assert.equal((await status()).cursor,history+1);
  await localDocxDriver(context).history('撤销');
  await until(async()=>JSON.stringify(await contents())===JSON.stringify(plain),'both undo');
  await until(async()=>(await collected()).length===2,'restore two highlights');
  assert.deepEqual(await collected(),['one','two']);
  const selection=await evaluate('(()=>{const s=getSelection();return [s.toString(),s.anchorOffset,s.focusOffset]})()');
  assert.equal(selection[0],'one');
  assert.ok(selection[1]>selection[2]);
  await shot('docx-k082-restored');
  await localDocxDriver(context).history('重做');
  await result();
  await test.reopen();
  await result();
  test.report('ranges',{ids,plain,selection,after:await contents()});
  passed('DOCX-K-082');
}

export async function checkRelocate(context){
  const {until,passed,shot}=context;
  const {word,select,press,cursor,status}=localDocxDriver(context);
  const test=probe(context,relocateFixtures[0]);
  await test.open();
  const [,a,t,b]=(await word()).blocks;
  const p=t.rows[1].cells[0].blocks[0];
  const stale=await test.read({scope:'paragraph',id:p.id});
  const old=(await status()).cursor;
  await select(paragraph(a.id),paragraph(b.id),4,3,true);
  await press('Backspace','Backspace',8);
  const expected=a.text.slice(0,4)+b.text.slice(3);
  const moved=async()=>until(async()=>(await word()).blocks[1]?.text===expected,'delete one complete table');
  await moved();
  const caret=await until(async()=>{const c=await cursor();return c?.id===a.id&&c.offset===4&&c},'nearest body position');
  await assert.rejects(test.edit({kind:'word.editTextSelection',paragraphId:p.id,startOffset:0,endOffset:0,text:'旧',
    nodeRef:stale.nodeRef}),/版本|重新读取|snapshot|reference|目标|nodeRef/u);
  assert.equal((await status()).cursor,old+1);
  await shot('docx-k083-relocated');
  await localDocxDriver(context).history('撤销');
  await until(async()=>(await word()).blocks[2]?.id===t.id,'table undone');
  await localDocxDriver(context).history('重做');
  await moved();
  await test.reopen();
  await moved();
  test.report('relocation',{caret,oldCell:p.id,body:a.id});
  passed('DOCX-K-083');
}

export async function checkOffscreen(context){
  const test=probe(context,offscreenFixtures[0]);
  // The authored document is shorter than the 100-page virtualization threshold.
  // Prepend forced pages only to the workspace copy. Keep the original ending intact.
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+Array.from({length:102},(_,i)=>
    '<w:p w14:paraId="'+(0x22500000+i).toString(16)+'"><w:pPr><w:pageBreakBefore/></w:pPr>'+
    '<w:r><w:t>Page spacer '+(i+1)+'</w:t></w:r></w:p>').join('')));
  await context.resize(1550,936);
  await context.openOffice(offscreenFixtures[0],'.document-body .office-page[data-document-page]');
  const {evaluate,until,shot,passed}=context;
  const first=await until(async()=>{try{return await test.read({scope:'page',page:1})}catch{return false}},'first page');
  const last=first.pageCount;
  const selector='.document-body .office-page[data-document-page="'+last+'"]';
  const mounted=()=>evaluate('Boolean(document.querySelector('+JSON.stringify(selector+' p[data-paragraph]')+'))');
  assert.ok(last>100);
  await until(async()=>!(await mounted()),'last page parked');
  const before=await test.read({scope:'page',page:last,limit:100});
  assert.ok(before.items.length);
  assert.equal(await mounted(),false);
  await evaluate('document.querySelector('+JSON.stringify(selector)+').scrollIntoView()');
  await until(mounted,'last page mounted');
  const after=await test.read({scope:'page',page:last,limit:100});
  assert.deepEqual(after.items,before.items);
  assert.deepEqual(after.metrics,before.metrics);
  const visible=await evaluate('[...document.querySelectorAll('+JSON.stringify(selector+' p[data-paragraph]')+')].map(p=>p.dataset.paragraph)');
  assert.ok(before.items.some(i=>visible.includes(i.paragraphId)));
  await shot('docx-k225-last');
  const one=paragraph('word:para:22500064'),two=paragraph('word:para:22500065');
  await evaluate('document.querySelector(\'.office-page[data-document-page="101"]\').scrollIntoView()');
  await until(()=>evaluate('!!document.querySelector('+JSON.stringify(one)+') && !!document.querySelector('+JSON.stringify(two)+')'),'activate adjacent pages');
  const copied=await evaluate(`(()=>{
    const a=document.querySelector(${JSON.stringify(one)}),b=document.querySelector(${JSON.stringify(two)});
    if(a.closest('.office-page')===b.closest('.office-page'))throw new Error('Expected separate pages');
    const range=new Range();
    range.setStart(a,0);range.setEnd(b,b.childNodes.length);
    const sel=getSelection();sel.removeAllRanges();sel.addRange(range);
    const data=new DataTransfer();
    a.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
    return {text:data.getData('text/plain'),html:data.getData('text/html'),middle:document.querySelectorAll('.office-page[data-document-page="50"] p[data-paragraph]').length};
  })()`);
  assert.equal(copied.middle,0);
  assert.ok(copied.html.includes('Page spacer 101')&&copied.html.includes('Page spacer 102'));
  assert.ok(!copied.html.includes('Echo Ink QA'));
  assert.equal(copied.text,'Page spacer 101\nPage spacer 102');
  test.report('offscreen',{before,after,visible,copied});
  passed('DOCX-K-225');
}
export const bandFixtures=['docx-73-south-reach-cell-border-priorities.docx'];
export async function checkBand(context){
  const {evaluate,until,shot,passed}=context;
  const test=probe(context,bandFixtures[0]);
  test.prepare((xml,parts)=>{
    const key='word/styles.xml';
    const region=(name,fill)=>'<w:tblStylePr w:type="'+name+'"><w:tcPr><w:shd w:val="clear" w:fill="'+fill+'"/></w:tcPr></w:tblStylePr>';
    const custom='<w:style w:type="table" w:styleId="Bands93"><w:name w:val="Bands"/><w:basedOn w:val="TableGrid"/>'+
      region('band1Horz','CADDEE')+region('firstRow','223344')+region('firstCol','456789')+
      region('nwCell','ABCDEF')+region('seCell','FF0000')+'</w:style>';
    parts[key]=strToU8(strFromU8(parts[key]).replace('</w:styles>',custom+'</w:styles>'));
    return xml;
  });
  await test.open();
  const {word,history}=localDocxDriver(context);
  const grid=async()=>(await word()).blocks.find(t=>t.type==='table');
  const change=async cmd=>test.edit({tableId:(await grid()).id,...cmd});
  const colors=async()=>(await grid()).rows.map(r=>r.cells.map(c=>c.shading?.fill??''));
  const rgb=hex=>hex?'rgb('+hex.slice(1).match(/../g).map(s=>parseInt(s,16)).join(', ')+')':'';
  const verify=expected=>until(async()=>{
    if(JSON.stringify(await colors())!==JSON.stringify(expected))return false;
    const cells='table[data-word-table="'+(await grid()).id+'"] [data-word-cell]';
    const fills=await evaluate('[...document.querySelectorAll('+JSON.stringify(cells)+')].map(c=>c.style.backgroundColor)');
    return JSON.stringify(fills)===JSON.stringify(expected.flat().map(rgb));
  },'model and cell backgrounds agree');
  const first=['#ABCDEF','#223344','#223344'],stripe=['#456789','#CADDEE','#CADDEE'],plain=['#456789','',''];
  await change({kind:'word.setTableProperties',properties:{styleId:'Bands93'}});
  await verify([first,stripe,plain]);
  await change({kind:'word.setTableCellProperties',cellId:(await grid()).rows[1].cells[2].id,
    properties:{shading:{fill:'#BBCCDD',pattern:'clear'}}});
  await verify([first,['#456789','#CADDEE','#BBCCDD'],plain]);
  await change({kind:'word.insertTableRow',referenceRowId:(await grid()).rows[0].id,position:'before'});
  const before=[first,stripe,['#456789','','#BBCCDD'],stripe];
  await verify(before);
  const start=(await grid()).rows[0].cells;
  await change({kind:'word.reorderTableBand',axis:'column',fromId:start[2].id,toId:start[0].id,position:'before'});
  const after=[first,stripe,['#BBCCDD','',''],stripe];
  await verify(after);
  await history('撤销');
  await verify(before);
  await history('重做');
  await verify(after);
  await shot('docx-k093-reordered');
  await test.reopen();
  await verify(after);
  test.report('k093',{before,after});
  passed('DOCX-K-093');
}

export const navigationFixtures=['docx-81-spillway-review-count-and-anchors.docx'];
export async function checkNavigation(context){
  const {mouseClick,evaluate,until,shot,passed}=context;
  const test=probe(context,navigationFixtures[0]);
  // The base register contains review anchors but no tracked insertions.
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+[1,2,3].map(i=>
    '<w:p w14:paraId="2050000'+i+'"><w:ins w:id="205'+i+'" w:author="'+(i===2?'林':'徐')+
    '" w:date="2026-01-01T00:00:00Z"><w:r><w:t>'+
    (i===2?'跨页修订测试内容'.repeat(680):'核对修订'+i)+'</w:t></w:r></w:ins></w:p>').join('')));
  await test.open();
  const before=await test.read({scope:'overview'});
  const revisions=await test.read({scope:'revisions',limit:100});
  const ids=[...new Set(revisions.items.map(r=>r.logicalId))];
  assert.equal(ids.length,3);
  assert.equal(before.logicalRevisionCount,ids.length);
  const pages=await evaluate('[...new Set([...document.querySelectorAll(\'[data-word-revision="2052"]\')].map(n=>n.closest("[data-document-page]")?.dataset.documentPage))]');
  assert.ok(pages.length>=2,JSON.stringify(pages));
  const ribbon='.document-ribbon:not([hidden])';
  await mouseClick(ribbon+' [role=tab][aria-label="审阅"]');
  const next=ribbon+' button[aria-label="下一条修订"]';
  const hits=[];
  for(const id of ids){
    await mouseClick(next);
    const hit=await until(async()=>{
      const found=await evaluate('document.querySelector("[data-word-revision-located]")?.dataset.wordRevision');
      return id===found&&found;
    },'review target '+id);
    hits.push(hit);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  }
  await until(()=>evaluate('document.querySelector('+JSON.stringify(next)+').disabled'),'end of logical revision list');
  assert.deepEqual(hits,ids);
  await shot('docx-k205-navigation');
  test.report('k205',{pages,hits,ids});
  passed('DOCX-K-205');
}
export const baselineFixtures=['docx-23-valve-marker-pictures.docx'];
export async function checkMixedBaseline(context){
  const {evaluate,shot,until,passed}=context;
  const test=probe(context,baselineFixtures[0]);
  const id='word:para:11600001',second='word:para:11600002';
  test.prepare(xml=>{
    const source=xml.match(/<w:drawing><wp:inline\b[\s\S]*?<\/wp:inline><\/w:drawing>/u)?.[0];
    assert.ok(source);
    const picture=source.replaceAll('cx="2157984"','cx="228600"').replaceAll('cy="1348740"','cy="142875"');
    const math='<m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>3</m:t></m:r></m:den></m:f></m:oMath>';
    const props='<w:pPr><w:spacing w:line="240" w:lineRule="atLeast" w:before="0" w:after="0"/></w:pPr>';
    return xml.replace(source,'').replace('<w:body>','<w:body><w:p w14:paraId="11600001">'+props+
      '<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t>汉gyp</w:t></w:r>'+math+'<w:r>'+picture+'</w:r></w:p>'+
      '<w:p w14:paraId="11600002">'+props+'<w:r><w:t>下一行 baseline</w:t></w:r></w:p>');
  });
  await test.open();
  const {history}=localDocxDriver(context);
  const read=()=>evaluate(`(()=>{
    const p=document.querySelector(${JSON.stringify(paragraph(id))}),next=document.querySelector(${JSON.stringify(paragraph(second))});
    const math=p?.querySelector('math'),img=p?.querySelector('img');
    if(!next||!img?.naturalWidth||!math)return;
    const base=p.getBoundingClientRect(),r=new Range();
    const box=obj=>{
      const b=obj.getBoundingClientRect();
      return [b.left-base.left,b.top-base.top,b.right-base.left,b.bottom-base.top];
    };
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let t;
    do{t=walker.nextNode()}while(t&&!t.data.includes('汉'));
    if(!t)return;
    r.setStart(t,0);
    let end=t;
    while(end&&!end.data.includes('p'))end=walker.nextNode();
    if(!end)return;
    r.setEnd(end,end.data.indexOf('p')+1);
    const letters=box(r),f=getComputedStyle(t.parentElement);
    const canvas=document.createElement('canvas').getContext('2d');
    canvas.font=f.fontSize+' '+f.fontFamily;
    const metrics=canvas.measureText('汉gyp');
    // The fixture includes a cropped raster. Only its visible intersection
    // with the crop viewport contributes to painted bounds.
    const image=box(img);
    for(let n=img.parentElement;n&&n!==p;n=n.parentElement){
      const style=getComputedStyle(n),clip=box(n);
      for(const [axis,k] of [[style.overflowX,0],[style.overflowY,1]]){
        if(axis!=='hidden'&&axis!=='clip')continue;
        image[k]=Math.max(image[k],clip[k]);image[k+2]=Math.min(image[k+2],clip[k+2]);
      }
    }
    return {letters,math:box(math),image,raster:box(img),line:box(p),next:box(next),
      font:parseFloat(f.fontSize),rise:metrics.actualBoundingBoxAscent,drop:metrics.actualBoundingBoxDescent,
      ascent:metrics.fontBoundingBoxAscent,descent:metrics.fontBoundingBoxDescent};
  })()`);
  const verify=async larger=>{
    const data=await until(async()=>{const m=await read();return m&&(m.image[3]-m.image[1]>30)===larger&&m},'mixed inline resources and type').catch(async e=>{
      const html=await evaluate('document.querySelector('+JSON.stringify(paragraph(id))+')?.innerHTML');
      throw new Error(e.message+' '+JSON.stringify(await read())+' '+html?.slice(0,450)+' '+html?.slice(-320));
    });
    assert.ok(data.rise>0 && data.drop>0 && data.descent>0 && data.ascent>0);
    assert.ok(data.next[1]>=data.line[3]-.5);
    for(const rect of [data.letters,data.math,data.image]){
      assert.ok(rect[2]>rect[0]&&rect[3]>rect[1]&&rect[3]<=data.next[1]+1&&rect[1]>=-1,JSON.stringify(data));
    }
    assert.ok(data.letters[2]<=data.math[0]+1 && data.math[2]<=data.image[0]+1,JSON.stringify(data));
    return data;
  };
  const before=await verify(false);
  await test.edit({kind:'word.setImageProperties',drawingId:'1',width:64,height:40});
  const after=await verify(true);
  assert.ok(after.next[1]>before.next[1]+10);
  await shot('docx-k116-mixed-baseline');
  await history('撤销');assert.deepEqual(await verify(false),before);
  await history('重做');assert.deepEqual(await verify(true),after);
  await test.reopen();
  const cold=await verify(true);
  assert.deepEqual(cold,after);
  test.report('k116',{before,after,cold});
  passed('DOCX-K-116');
}
export const noteShiftFixtures=['docx-12-footnotes-across-pages.docx'];

export async function checkNoteShift(context){
  const test=probe(context,noteShiftFixtures[0]);
  const {evaluate,until,shot,passed}=context;
  // Place the two original references on one page before shifting the second.
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr\b)/u,'<w:body>'+[1,2].map(n=>
    '<w:p w14:paraId="1940000'+n+'"><w:r><w:t>校核 '+n+'</w:t></w:r><w:r><w:footnoteReference w:id="'+n+'"/></w:r></w:p>').join('')));
  await test.open();
  const {word,history}=localDocxDriver(context);
  const marks=()=>evaluate(`[...document.querySelectorAll('.document-body [data-word-note-ref]')].map(r=>{
    const key=r.dataset.wordNoteRef,b=document.querySelector('[data-word-note-back="'+key+'"]');
    return [r.textContent,Number(r.closest('[data-document-page]').dataset.documentPage),b?.textContent];
  })`);
  const id=(await word()).sections[0].id;
  const evidence=[];
  const pageBreak=on=>test.edit({kind:'word.setParagraphFormat',paragraphId:'word:para:19400002',paragraphFormat:{pageBreakBefore:on}});
  const match=(restart,moved)=>until(async()=>{
    const labels=await marks();
    const second=moved&&restart==='eachPage'?'III':'IV';
    return JSON.stringify(labels)===JSON.stringify([['III',1,'III'],[second,moved?2:1,second]])&&labels;
  },'footnote numbering '+restart+' after shift '+moved);
  for (const [i,restart] of ['continuous','eachSect','eachPage'].entries()){
    if(i){
      const edit='button.document-mode[aria-label="编辑"]';
      if(await evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await context.mouseClick(edit);
      await until(()=>evaluate("Boolean(document.querySelector('.document-body[data-word-paper-editor]'))"),'resume editing the reopened copy');
      await pageBreak(false);
    }
    await test.edit({kind:'word.setSectionLayout',sectionId:id,noteNumbering:{noteType:'footnote',
      start:3,format:'upperRoman',position:'pageBottom',restart}});
    const before=await match(restart,false);
    await pageBreak(true);
    const after=await match(restart,true);
    await history('撤销');await match(restart,false);
    await history('重做');await match(restart,true);
    await shot('docx-k194-'+restart);
    await test.reopen();
    await match(restart,true);
    assert.equal((await word()).sections[0].noteNumbering.footnote.restart,restart);
    evidence.push({restart,before,after});
  }
  test.report('k194',evidence);
  passed('DOCX-K-194');
}

export async function checkNoteNotice(context){
  const {evaluate,until,shot,passed}=context;
  const test=probe(context,noteShiftFixtures[0]);
  await test.open();
  const {word,history}=localDocxDriver(context);
  const paragraph=(await word()).blocks.find(p=>p.text?.startsWith('Calibration log'));
  assert.ok(paragraph);
  const commands=['footnote','endnote'].map(noteType=>({kind:'word.updateNoteSpecialStory',noteType,
    storyKind:'continuation-notice',text:'续页专用'+noteType}));
  commands.push({kind:'word.insertNote',noteType:'endnote',paragraphId:paragraph.id,offset:4,
    text:'ENDSTART '+'合并核对 annotation '.repeat(810)+' ENDSTOP'});
  const read=()=>evaluate(`(()=>{
    const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
    const res={};
    for(const type of ['footnote','endnote']){
      const continued=[],notices=[],fragments=[];
      for(const page of pages){
        const n=Number(page.dataset.documentPage);
        for(const entry of page.querySelectorAll('[data-word-note-key^="'+type+':"]')){
          if(entry.hasAttribute('data-word-footnote-continuation'))continued.push(n);
          fragments.push(entry.querySelector('.word-note-content')?.textContent);
        }
        for(const q of page.querySelectorAll('[data-word-note-notice="'+type+'"]'))
          notices.push([n,q.textContent]);
      }
      res[type]={continued:[...new Set(continued)],notices,fragments:fragments.join('').length,
        tokens:fragments.join('').split('annotation').length-1};
    }
    return res;
  })()`);
  const verify=async()=>{
    const result=await until(async()=>{
      const v=await read();
      return v.footnote.notices.length&&v.endnote.notices.length&&v;
    },'both notice stories on continuation pages').catch(async err=>{throw new Error(err.message+JSON.stringify(await read()))});
    for(const [type,r] of Object.entries(result)){
      assert.ok(r.continued.length);
      assert.deepEqual(r.notices,r.continued.map(n=>[n,'续页专用'+type]));
    }
    assert.equal(result.endnote.tokens,810);
    assert.equal((await test.read({scope:'search',query:'续页专用'})).items.length,0);
    return result;
  };
  await test.edit({kind:'document.batch',commands});
  const changed=await verify();
  await history('撤销');
  await until(async()=>!(await read()).endnote.notices.length,'remove notices on undo');
  await history('重做');
  assert.deepEqual(await verify(),changed);
  await evaluate('document.querySelector("[data-word-note-notice=endnote]").scrollIntoView()');
  await shot('docx-k196-endnote');
  await test.reopen();
  assert.deepEqual(await verify(),changed);
  test.report('k196',changed);
  passed('DOCX-K-196');
}
