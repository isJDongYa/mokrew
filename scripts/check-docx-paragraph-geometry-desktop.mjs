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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const orderedFiles=['docx-19-operating-procedures-numbering.docx'];
export const numeratorFiles=['docx-33-reservoir-flow-equations.docx'];

export function sample(ctx,name,record) {
  const test=probe(ctx,name),d=localDocxDriver(ctx),copy=assertTestCopy(ctx.project,name);
  const report={name,source:copy.hash,build:readFileSync(join(ctx.tree,'tree-lock.sha256'),'utf8').trim(),events:[]};
  const save=()=>test.report(record,report);
  const capture=async(label,data)=>{
    const {revision,cursor,dirty}=await d.status();
    report.events.push({label,revision,cursor,dirty,...data});
    save();
  };
  const reopen=async()=>{
    await test.reopen();
    report.saved=copy.check();
    assert.notEqual(report.saved,report.input);
    save();
    return strFromU8(unzipSync(readFileSync(join(ctx.project,name)))['word/document.xml']);
  };
  const start=async()=>{
    report.input=copy.check();
    save();
    await test.open();
  };
  return {test,d,start,reopen,capture};
}

function markerGeometry(ids) {
  return ids.map(id=>{
    const p=document.querySelector('.document-body p[data-paragraph="'+id+'"]');
    const mark=p?.querySelector('.word-list-marker');
    if(!mark)return;
    const shape=mark.getBoundingClientRect(),box=p.getBoundingClientRect();
    const caret=new Range(),walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const text=walker.nextNode();
    if(!text)return;
    caret.setStart(text,0);
    caret.collapse(true);
    const zoom=box.width/p.offsetWidth;
    return {label:mark.dataset.listMarker,drawn:getComputedStyle(mark,'::before').content,text:p.textContent,
      width:Math.round(shape.width/zoom*10)/10,indent:parseFloat(getComputedStyle(mark).minInlineSize)||0,
      advance:Math.round((caret.getBoundingClientRect().left-shape.left)/zoom*10)/10};
  });
}

export async function checkOrderedContinuation(ctx){
  const {until,evaluate,shot,passed}=ctx;
  const {test,d,start,reopen,capture}=sample(ctx,orderedFiles[0],'numbering-branches');
  await start();
  const blocks=(await d.word()).blocks;
  const child='word:para:17200019',next=blocks[15].id;
  const first=['1.','1.A)','i.','ii.','1.B)','2.','2.A)','iii.'];
  const regular=['3.','7.','8.'];
  const initial=[...first,...regular];
  const moved=[...first,'2.B)'];
  const project=async(label,expected)=>{
    const list=await until(async()=>{
      const items=(await d.word()).blocks.filter(b=>b.numberingId).slice(0,expected.length);
      return items.every((b,i)=>b.listMarker?.text===expected[i]) && items;
    },'computed list '+label);
    const ids=list.map(p=>p.id);
    const inspect=()=>evaluate('('+markerGeometry.toString()+')('+JSON.stringify(ids)+')');
    const boxes=await until(async()=>{
      const rows=await inspect();
      return rows.every((r,i)=>r?.label===expected[i]&&r.text===list[i].text)&&rows;
    },'drawn markers '+label);
    const state=list.map(p=>({id:p.id,marker:p.listMarker.text,level:p.numberingLevel,list:p.numberingId,
      hanging:p.paragraphFormat.hangingIndent,left:p.paragraphFormat.leftIndent,text:p.text}));
    await capture(label,{state,boxes});
    for(const [i,row] of state.entries()){
      const box=boxes[i];
      assert.equal(JSON.parse(box.drawn),row.marker);
      assert.equal(box.text,row.text);
      assert.ok(!row.text.startsWith(row.marker));
      assert.ok(box.width>0&&box.advance>=box.width-.7);
      if(box.indent)assert.ok(box.width>=box.indent-.3);
      assert.equal(row.left,24*(row.level+1));
      assert.equal(row.hanging,21);
    }
    for(const p of state.filter(p=>[child,next].includes(p.id))) {
      const data=await test.read({scope:'paragraph',id:p.id});
      assert.equal(data.text,p.text);
    }
    return {state,boxes};
  };
  let previous=initial;
  let baseline=await project('initial',initial);
  const cycle=async(label,command,expected)=>{
    await test.edit(command);
    const changed=await project(label,expected);
    await shot('numbering-'+label);
    await d.history('撤销');
    assert.deepEqual(await project(label+'-undo',previous),baseline);
    await d.history('重做');
    assert.deepEqual(await project(label+'-redo',expected),changed);
    previous=expected;
    baseline=changed;
  };
  await cycle('split',{kind:'word.splitAtSelection',paragraphId:blocks[11].id,newParagraphId:child,startOffset:5,endOffset:5},
    [...first,'iv.',...regular]);
  await cycle('promote',{kind:'word.editList',action:'level',startParagraphId:child,delta:-1},[...moved,...regular]);
  await cycle('restart',{kind:'word.editList',action:'restart',startParagraphId:next,start:14},[...moved,'3.','14.','15.']);
  await cycle('continue',{kind:'word.editList',action:'continue',startParagraphId:next},[...moved,'3.','4.','5.']);
  const xml=await reopen();
  assert.ok(xml.includes('17200019'));
  const runs=[...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(match=>match[1]);
  assert.ok(!runs.includes('2.B)')&&!runs.includes('14.'));
  const cold=await project('cold',previous);
  assert.deepEqual(cold.state.map(({id,...item})=>item),baseline.state.map(({id,...item})=>item));
  assert.deepEqual(cold.boxes,baseline.boxes);
  await shot('numbering-reopened');
  passed('DOCX-07-ST-02');
}

export async function checkFormulaBoundary(ctx){
  const {until,evaluate,shot,passed}=ctx;
  const {test,d,start,reopen,capture}=sample(ctx,numeratorFiles[0],'math-inline');
  test.prepare(xml=>xml.replace('<w:p w14:paraId="33000001">','$&<w:pPr><w:ind w:right="5600"/></w:pPr>'));
  await start();
  const first='word:para:33000001',second='word:para:33000002';
  const selector='.document-body .office-page [data-paragraph="'+first+'"]';
  const equations=async()=>{
    const {items}=await test.read({scope:'equations',limit:20});
    return Promise.all([first,second].map(async paragraphId=>{
      const {id}=items.find(x=>x.paragraphId===paragraphId);
      return (await test.read({scope:'equations',id})).item;
    }));
  };
  const original=await equations();
  const wide='coefficient+3'+'+delta'.repeat(11);
  const path=[0,1,0,0];
  const expanded=structuredClone(original[0].ast);
  const leaf=path.reduce((n,i)=>n.children.filter(c=>c.kind==='element')[i],expanded).children[0];
  const expected=leaf.text;
  assert.equal(expected,'coefficient+3');
  leaf.text=wide;
  const inspect=async(label,changed)=>{
    const current=await equations();
    assert.deepEqual(current[0].ast,changed?expanded:original[0].ast);
    assert.deepEqual(current[1].ast,original[1].ast);
    const view=await until(async()=>{
      const shape=await evaluate(`(()=>{
        const p=document.querySelector(${JSON.stringify(selector)}),math=p?.querySelector('math');
        const f=math?.querySelector('mfrac');
        if(!f)return;
        return {den:f.children[1].textContent,num:f.children[0].textContent,root:!!f.querySelector('msqrt'),
          overflow:p.hasAttribute('data-word-equation-overflow'),description:p.title,display:math.getAttribute('display'),
          fragments:math.getClientRects().length,text:p.textContent};
      })()`);
      return shape?.den===(changed?wide:expected)&&shape;
    },'painted inline fraction '+label);
    const pages=await test.pages('math-'+label);
    const breaks=pages.flatMap(p=>p.metrics.decisions).filter(x=>x.nodeId===first&&x.reason==='equation-overflow');
    await capture(label,{current,view,breaks});
    assert.equal(view.overflow,changed);
    assert.ok(view.display==='inline'&&view.fragments===1&&view.root);
    assert.equal(breaks.length,changed?1:0);
    if(changed){
      assert.ok(breaks[0].required>breaks[0].available&&breaks[0].available>0);
      assert.match(view.description,/公式超出/u);
    }
    return {view,breaks};
  };
  const prior=await inspect('initial',false);
  await test.edit({kind:'word.editMathSlot',paragraphId:first,ordinal:original[0].ordinal,path,expected,text:wide});
  const after=await inspect('expanded',true);
  await shot('math-overflow-inline');
  await d.history('撤销');assert.deepEqual(await inspect('undo',false),prior);
  await d.history('重做');assert.deepEqual(await inspect('redo',true),after);
  const xml=await reopen();
  assert.equal(xml.split(wide).length,2);
  assert.deepEqual(await inspect('reopened',true),after);
  await shot('math-overflow-reopened');
  passed('DOCX-07-AD-05');
}

export const keepFiles=['docx-15-paragraph-pagination.docx'];
export const nestedFiles=['docx-03-repeated-table-headers.docx'];
const address=n=>'word:para:B7'+String(n).padStart(6,'0');
const para=(id,text,pitch=600,props='')=>'<w:p w14:paraId="'+address(id).slice(-8)+'"><w:pPr>'+props+
  '<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="'+pitch+'" w:lineRule="exact"/>'+
  '</w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';
const body=(content,height=4200)=>xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,
  '<w:body>'+content+'<w:sectPr><w:pgSz w:w="8640" w:h="'+height+'"/>'+
  '<w:pgMar w:left="720" w:right="720" w:top="600" w:bottom="600" w:header="320" w:footer="320"/></w:sectPr></w:body>');
const row=(value,props='')=>'<w:tr><w:trPr>'+props+'</w:trPr><w:tc><w:tcPr><w:tcW w:w="6800" w:type="dxa"/></w:tcPr>'+value+'</w:tc></w:tr>';
const table=content=>'<w:tbl><w:tblPr><w:tblW w:w="6800" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
  '<w:tblGrid><w:gridCol w:w="6800"/></w:tblGrid>'+content+'</w:tbl>';

async function traceFlow(ctx,api,name) {
  const {test,capture}=api;
  await ctx.until(async()=>{
    try {
      const p=await test.read({scope:'page',page:1,limit:1});
      return p.metrics&&p.pageCount===await ctx.evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length');
    }catch(e){if(!/布局|版本|分页/u.test(e.message))throw e}
  },'settled '+name);
  const pages=await test.pages('flow-'+name);
  const groups=pages.map(p=>p.items.map(i=>i.text));
  const decisions=pages.flatMap((p,i)=>p.metrics.decisions.map(b=>({page:i+1,...b})));
  const rows=await ctx.evaluate(`[...document.querySelectorAll('.document-body .office-page[data-document-page]')].flatMap(p=>{
    const scale=p.getBoundingClientRect().width/p.offsetWidth;
    return [...p.querySelectorAll('tr[data-word-row]')].map(row=>({id:row.dataset.wordRow,
      page:Number(p.dataset.documentPage),canSplit:row.dataset.wordCanSplit,fragment:row.dataset.wordRowFragment,
      height:Math.round(row.getBoundingClientRect().height/scale*16)/16,
      text:[...row.querySelectorAll('p[data-paragraph]')].map(p=>p.textContent)}));
  })`);
  const current={groups,decisions,rows};
  await capture(name,current);
  return current;
}

async function verifyCycles(ctx,api,changes,check) {
  const {test,d,reopen}=api;
  const base=(await d.status()).cursor;
  const trace=async(label,n)=>{
    if(n!=null)await ctx.until(async()=>(await d.status()).cursor===base+n,label+' revision');
    return traceFlow(ctx,api,label);
  };
  let previous=await trace('base',0);
  check(previous,0);
  await ctx.shot('before-change');
  for(const [i,{command,label}] of changes.entries()){
    await test.edit(command);
    const current=await trace(label,i+1);
    check(current,i+1);
    await ctx.shot(label);
    await d.history('撤销');
    assert.deepEqual(await trace(label+'-undo',i),previous);
    await d.history('重做');
    assert.deepEqual(await trace(label+'-redo',i+1),current);
    previous=current;
  }
  await reopen();
  const cold=await trace('reopened');
  await ctx.shot('after-reopen');
  assert.deepEqual(cold,previous);
}

export async function checkKeepEnvelope(ctx) {
  const api=sample(ctx,keepFiles[0],'chain-budget');
  const next='<w:keepNext/>';
  const content=para(1,'Front')+para(2,'Lead')+para(3,'NEXT',600,next)+para(4,'PAIR',600,next)+para(5,'Target');
  api.test.prepare(body(content));
  await api.start();
  const gap=(spaceAfter,label)=>({label,command:{kind:'word.setParagraphFormat',paragraphId:address(5),paragraphFormat:{spaceAfter}}});
  const head=['Front','Lead'],chain=['NEXT','PAIR','Target'];
  const variants=[[[...head,...chain]],[head,chain],[[...head,'NEXT'],['PAIR','Target']]];
  await verifyCycles(ctx,api,[gap(36,'whole'),gap(72,'suffix')],(result,index)=>{
    assert.deepEqual(result.groups,variants[index]);
    const breaks=result.decisions.filter(d=>d.reason.startsWith('keep-next'));
    assert.deepEqual(breaks.map(b=>[b.nodeId,b.reason]),[
      [],[[address(3),'keep-next']],[[address(3),'keep-next-relaxed'],[address(4),'keep-next']],
    ][index]);
    if(index===1)assert.ok(breaks[0].required>breaks[0].available&&breaks[0].required<=200);
    if(index===2)assert.ok(breaks[0].required>200&&breaks[1].required<=200&&breaks[1].available<breaks[1].required);
  });
  ctx.passed('DOCX-07-PG-10');
}

export async function checkRowEnvelope(ctx) {
  const api=sample(ctx,nestedFiles[0],'row-budget');
  const lines=(n,offset)=>Array.from({length:n},(_,i)=>para(i+offset,'Track '+(i+offset),480)).join('');
  const allowed='<w:cantSplit w:val="0"/>';
  api.test.prepare(body(lines(4,1)+table(row(lines(5,5),allowed)+row(lines(10,10),allowed))+para(20,'Tail',480),4800));
  await api.start();
  const t=(await api.d.word()).blocks.find(b=>b.type==='table');
  const freeze=(label,index)=>({label,command:{kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[index].id,properties:{cantSplit:true}}});
  await verifyCycles(ctx,api,[freeze('medium',0),freeze('oversize',1)],({groups,decisions,rows},n)=>{
    assert.deepEqual(groups.flat(),[...Array.from({length:19},(_,i)=>'Track '+(i+1)),'Tail']);
    const short=rows.filter(r=>r.id===t.rows[0].id),long=rows.filter(r=>r.id===t.rows[1].id);
    if(n===0)assert.ok(short.length>1&&short[0].page===1&&short[0].canSplit==='true');
    else assert.ok(short.length===1&&short[0].page===2&&short[0].canSplit==='false');
    assert.ok(long.length>1&&long.slice(1).every(r=>r.fragment==='continuation'));
    assert.ok(long.every(r=>r.canSplit===(n===2?'false':'true')));
    assert.equal(decisions.some(d=>d.reason==='cant-split-relaxed'&&d.nodeId===t.rows[1].id),n===2);
    assert.ok(!decisions.some(d=>d.reason==='row-overflow'));
  });
  ctx.passed('DOCX-07-FL-03');
}

export async function checkNestedEnvelope(ctx){
  const api=sample(ctx,nestedFiles[0],'nested-budget');
  const lead=para(1,'Before',540)+para(2,'Check',540);
  const outer=table(row(para(3,'Title',480))+
    row(para(4,'Above',360)+table(row(para(5,'Inner',360)))+para(6,'Below',360),'<w:cantSplit/>')+
    row(para(7,'After',480)));
  api.test.prepare(body(lead+outer+para(8,'Tail',360),5100));
  await api.start();
  const t=(await api.d.word()).blocks.find(b=>b.type==='table');
  const parent=t.rows[1],nested=parent.cells[0].blocks.find(b=>b.type==='table').rows[0];
  const append=' inlet station'.repeat(21);
  let initial;
  await verifyCycles(ctx,api,[{label:'expand',command:{kind:'word.editTextSelection',paragraphId:address(5),startOffset:5,endOffset:5,text:append}}],
    (state,n)=>{
      const inner=state.rows.find(r=>r.id===nested.id),outer=state.rows.find(r=>r.id===parent.id);
      assert.ok(inner&&outer);
      assert.deepEqual(inner.text,['Inner'+(n?append:'')]);
      assert.deepEqual(outer.text,['Above',...inner.text,'Below']);
      assert.equal(inner.page,outer.page);
      if(!n){initial={inner,outer};assert.equal(inner.page,1);return}
      assert.equal(inner.page,2);
      assert.ok(inner.height>initial.inner.height);
      assert.equal(outer.height-initial.outer.height,inner.height-initial.inner.height);
      assert.deepEqual(state.groups.flat(),['Before','Check','Title',...outer.text,'After','Tail']);
    });
  ctx.passed('DOCX-07-FL-04');
}
function conditionalBody(xml){
 const token=t=>'<w:r><w:fldChar w:fldCharType="'+t+'"/></w:r>';
 const code=t=>'<w:r><w:instrText xml:space="preserve"> '+t+' </w:instrText></w:r>';
 const field=(run,value)=>token('begin')+run+token('separate')+'<w:r><w:t>'+value+'</w:t></w:r>'+token('end');
 const first=field(code('IF 2 > 1 "GOOD" "BAD"'),'OLD');
 const nested=field(code('IF')+field(code('COMPARE 2 = 02'),'1')+code('= 1 "PASS" "FAIL"'),'PASS');
 return xml.replace(/<w:body>[\s\S]*?<w:sectPr/u,'<w:body><w:p w14:paraId="FE000000"><w:r><w:t>Branch controls</w:t></w:r></w:p><w:p w14:paraId="FE000001">'+first+'</w:p><w:p w14:paraId="FE000002">'+nested+'</w:p><w:sectPr');
}

export const conditionalFiles=['arch07-input-40d44dea189d.docx'];
export async function checkConditionalBranch(ctx) {
  const {test,d,start,reopen,capture}=sample(ctx,conditionalFiles[0],'branch');
  test.prepare(conditionalBody);
  await start();
  const read=async()=>{
    const {items}=await test.read({scope:'fields'});
    return Promise.all(items.map(async({id})=>{
      const {field,syntax}=await test.read({scope:'fields',id});
      return {id,field,syntax};
    }));
  };
  const [a,b,c]=await read();
  const yes='IF 2 > 1 "GOOD" "BAD"',no='IF 1 > 2 "GOOD" "BAD"';
  const verify=async(label,instruction,result)=>{
    const data=await ctx.until(async()=>{
      const list=await read();
      return list[0]?.field.instruction===instruction&&list[0].field.result===result&&list;
    },'active branch '+label);
    const screen=await ctx.until(async()=>{
      const shown=await ctx.evaluate(`['FE000001','FE000002'].map(id=>document.querySelector('.document-body p[data-paragraph="word:para:'+id+'"]')?.textContent)`);
      return shown[0]===result&&shown[1]==='PASS'&&shown;
    },'rendered branch '+label);
    await test.pages('conditional-'+label);
    await capture(label,{data,screen});
    assert.equal(data[0].id,a.id);
    assert.equal(data[1].field.result,'1');
    assert.equal(data[1].field.instruction,'COMPARE 2 = 02');
    assert.deepEqual(data[2].syntax.items.filter(item=>item.kind==='field'),[{kind:'field',id:b.id}]);
    assert.equal(data[2].field.result,'PASS');
    assert.deepEqual(data[1].syntax,b.syntax);
    assert.deepEqual(data[2].syntax,c.syntax);
  };
  const refresh={kind:'word.refreshFields',fieldIds:[a.id]};
  const change=instruction=>({kind:'word.updateField',fieldId:a.id,instruction});
  let previous=[yes,'OLD'];
  await verify('initial',...previous);
  for(const [label,command,instruction,result]of [
    ['true',refresh,yes,'GOOD'],['invert',change(no),no,'GOOD'],['false',refresh,no,'BAD'],
    ['restore',change(yes),yes,'BAD'],['true-again',refresh,yes,'GOOD'],
  ]){
    await test.edit(command);
    await verify(label,instruction,result);
    if(command===refresh)await ctx.shot('condition-'+label);
    await d.history('撤销');await verify(label+'-undo',...previous);
    await d.history('重做');await verify(label+'-redo',instruction,result);
    previous=[instruction,result];
  }
  const xml=await reopen();
  assert.equal(xml.split('COMPARE 2 = 02').length,2);
  assert.equal(xml.split('w:fldCharType="begin"').length,4);
  await verify('cold',...previous);
  await ctx.shot('condition-reopened');
  ctx.passed('DOCX-07-FD-03');
}
function duplicateRef(xml){
 const token=t=>'<w:r><w:fldChar w:fldCharType="'+t+'"/></w:r>';
 const run=t=>'<w:r><w:t>'+t+'</w:t></w:r>';
 const p=(id,body)=>'<w:p w14:paraId="FE00001'+id+'">'+body+'</w:p>';
 const ref=token('begin')+'<w:r><w:instrText xml:space="preserve"> REF Basin </w:instrText></w:r>'+token('separate')+run('OLD')+token('end');
 return xml.replace(/<w:body>[\s\S]*?<w:sectPr/u,'<w:body>'+
   p(1,run('left-')+'<w:bookmarkStart w:id="22" w:name="Basin"/>'+run('North'))+
   p(2,run('South')+'<w:bookmarkEnd w:id="22"/>'+run('-right'))+
   p(3,run('Basin'))+p(4,ref)+'<w:sectPr');
}

export async function checkBookmarkEdges(ctx) {
  const api=sample(ctx,conditionalFiles[0],'ref-edges');
  const {test,d,capture}=api;
  test.prepare(duplicateRef);
  await api.start();
  const id=(await test.read({scope:'fields'})).items[0].id;
  const inspect=async(label,value,dirty,end,missing=false)=>{
    const {field,dependencies}=await test.read({scope:'fields',id});
    const marker=(await test.read({scope:'bookmarks'})).items[0]??null;
    const control=(await test.read({scope:'paragraph',id:'word:para:FE000013'})).text;
    const shown=await ctx.until(async()=>{
      const text=await ctx.evaluate('document.querySelector(\'.document-body p[data-paragraph="word:para:FE000014"]\')?.textContent');
      return text?.replaceAll('\n','')===value.replaceAll('\n','')&&text;
    },'drawn reference '+label);
    await test.pages('reference-'+label);
    await capture(label,{field,dependencies,marker,control,shown});
    assert.equal(field.result,value);
    assert.equal(control,'Basin');
    assert.equal(dependencies.dirty,dirty);
    assert.deepEqual(dependencies.sources,[{type:'bookmark',key:'basin'}]);
    if(missing){
      assert.equal(dependencies.problem,'field-bookmark-missing');
      assert.equal(marker,null);
      assert.notEqual(field.result,control);
    }else {
      assert.equal(marker.name,control);
      assert.deepEqual([marker.startParagraphId,marker.startOffset,marker.endParagraphId,marker.endOffset],
        ['word:para:FE000011',5,'word:para:FE000012',end]);
    }
  };
  const refresh={kind:'word.refreshFields',fieldIds:[id]};
  const edit=(suffix,startOffset,endOffset,text)=>({kind:'word.editTextSelection',paragraphId:'word:para:FE00001'+suffix,startOffset,endOffset,text});
  const first='North\nSouth',second='North\nSoXh',third='Nxorth\nSoXh';
  let previous=['OLD',true,5];
  await inspect('base',...previous);
  const initial=(await d.status()).cursor;
  for(const [i,[label,command,...expected]]of [
    ['both',refresh,first,false,5],
    ['tail',edit('2',2,4,'X'),first,true,4],
    ['tail-refresh',refresh,second,false,4],
    ['start',edit('1',6,6,'x'),second,true,4],
    ['start-refresh',refresh,third,false,4],
    ['remove',{kind:'word.deleteBookmark',bookmarkId:'22'},third,false,4,true],
  ].entries()){
    const cursor=initial+i;
    const wait=n=>ctx.until(async()=>(await d.status()).cursor===n,label+' cursor '+n);
    await test.edit(command);await wait(cursor+1);
    await inspect(label,...expected);
    if(label==='start-refresh'||label==='remove')await ctx.shot('ref-'+label);
    await d.history('撤销');await wait(cursor);
    await inspect(label+'-undo',...previous);
    await d.history('重做');await wait(cursor+1);
    await inspect(label+'-redo',...expected);
    previous=expected;
  }
  const before=await d.status();
  await test.edit(refresh);
  assert.equal((await d.status()).cursor,before.cursor);
  await inspect('missing-refresh',...previous);
  const xml=await api.reopen();
  assert.ok(!xml.includes('<w:bookmarkStart')&&!xml.includes('<w:bookmarkEnd'));
  assert.match(xml,/REF Basin/u);
  await inspect('reopened',...previous);
  await ctx.shot('ref-reopened');
  ctx.passed('DOCX-07-FD-06');
}
