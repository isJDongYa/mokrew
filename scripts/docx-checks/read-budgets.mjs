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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'read-budgets');
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import {channel} from 'node:diagnostics_channel';
import {tmpdir} from 'node:os';
import { join } from 'node:path';
import {readFileSync,readdirSync,writeFileSync,mkdirSync,mkdtempSync,realpathSync,rmSync} from 'node:fs';
import {unzipSync,zipSync} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { docxReadScopes } = await installed('contracts/dist/docx-read.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
const { rememberDocxLayout } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/layout.js');

const root=checkFiles.root;
const fixtures=join(root,'__echoink_document_fixtures__','docx');
const out=join(checkFiles.output,'read-budgets');
const hash=payload=>createHash('sha256').update(payload).digest('hex');
const report={tree:buildId(),samples:{},queries:[]};
function sample(prefix) {
  const name=readdirSync(fixtures).find(x=>x.startsWith('docx-'+prefix+'-')&&x.endsWith('.docx'));
  const bytes=readFileSync(join(fixtures,name));
  report.samples[name]=hash(bytes);
  return {name,bytes};
}
after(()=>{
  if(!out)return;
  mkdirSync(out,{recursive:true});
  writeFileSync(join(out,'budgets.json'),JSON.stringify(report,null,2)+'\n');
});

// Compare the ordered data, including individual cells where a large row spans
// several responses. A retryable budget refusal must resume at the same cursor.
function collect(read,selector,maxBytes,limit) {
  const {scope,commentText}=selector;
  const sequence=[],seen=new Set(),pages=[],refusals=[];
  let cursor,text='',isText=scope==='paragraph'||commentText;
  do {
    assert.ok(!seen.has(cursor),'repeated cursor '+cursor);
    seen.add(cursor);
    let reply,capacity=maxBytes;
    for(;;){
      try {reply=read({...selector,maxBytes:capacity,limit,cursor});break}
      catch(error) {
        if(error.code!=='docx-read-budget'||capacity===8388608)throw error;
        assert.equal(error.retryable,true);
        refusals.push({capacity,page:pages.length});
        capacity=Math.min(8388608,capacity*2);
      }
    }
    const bytes=Buffer.byteLength(JSON.stringify(reply));
    assert.ok(bytes<=capacity);
    const row=reply.word;
    assert.equal(row.complete,!row.nextCursor);
    assert.equal(row.nextOffset===undefined,!row.nextCursor);
    if(isText){
      assert.equal(row.startOffset,text.length);
      assert.ok(row.endOffset>row.startOffset||!row.length);
      assert.equal(row.text.length,row.endOffset-row.startOffset);
      if(!commentText)assert.equal(row.runs.map(r=>r.text).join(''),row.text);
      text+=row.text;
      if(!row.nextCursor)assert.equal(text.length,row.length);
    } else if(scope==='table'){
      for(const {cells,cellOffset=0,...metadata} of row.items){
        if(!cellOffset)sequence.push({...metadata,cells:[]});
        assert.equal(sequence.at(-1).id,metadata.id);
        assert.equal(sequence.at(-1).cells.length,cellOffset);
        sequence.at(-1).cells.push(...cells);
      }
    } else if(row.items){
      if(row.offset!==undefined)assert.equal(row.offset,sequence.length);
      sequence.push(...row.items);
    } else {
      assert.equal(row.nextCursor,undefined);
      sequence.push(row);
    }
    pages.push({bytes,offset:row.offset??row.startOffset,next:row.nextOffset,cell:row.items?.[0]?.cellOffset});
    cursor=row.nextCursor;
    assert.ok(pages.length<2000);
  } while(cursor);
  return {data:isText?text:sequence,pages,refusals};
}
function check(label,s,selectors,key=label) {
  const ast=s.ast(),state=s.state();
  const read=selector=>readDocxAgentView(ast,selector,key);
  for(const raw of selectors){
    const selector=typeof raw==='string'?{scope:raw}:raw;
    const isText=selector.scope==='paragraph'||selector.commentText;
    const row={sample:label,selector,limits:[]};
    const baseline=collect(read,selector,8388608,isText?8000:100);
    assert.ok(baseline.data.length>0,JSON.stringify(selector)+' has no data');
    row.length=baseline.data.length;
    row.digest=hash(JSON.stringify(baseline.data));
    for(const [capacity,count] of [[65536,63],[8192,13],[4096,3],[2048,1],[2048,100]]){
      const limit=isText?(count===1?128:8000):count;
      const {pages,data,refusals}=collect(read,selector,capacity,limit);
      assert.deepEqual(data,baseline.data,label+' '+JSON.stringify(selector)+' '+capacity);
      row.limits.push({capacity,limit,pages,refusals});
    }
    report.queries.push(row);
  }
  assert.strictEqual(s.ast(),ast);
  assert.deepEqual(s.state(),state);
}

test('AS-13 all AST scopes yield ordered data under progressively smaller limits',()=>{
  const run=(prefix,selectors)=>{
    const {name,bytes}=sample(prefix),s=open(name,bytes);
    try {check(prefix,s,typeof selectors==='function'?selectors(s):selectors)}
    finally {s.close()}
  };
  run('22',s=>{
    const {blocks,sections}=s.ast().word,paragraphs=blocks.filter(p=>p.type==='paragraph'&&p.text.length>2);
    const point=p=>({paragraphId:p.id,offset:1});
    rememberDocxLayout(s.ast(),'22',{serial:1,environment:'budgets',pages:[{label:'1',
      spans:paragraphs.map(p=>({paragraphId:p.id,start:0}))}],
      selection:{start:point(paragraphs[0]),end:point(paragraphs.at(-1)),backward:true}});
    return ['overview','body','styles','outline','stories','page','selection','digest','readingOrder','package',
      {scope:'section',id:sections[0].id},{scope:'paragraph',id:paragraphs[0].id},{scope:'search',query:'e'}];
  });
  run('20',s=>{
    const outer=s.ast().word.blocks.find(b=>b.rows),cell=outer.rows.flatMap(r=>r.cells).find(c=>c.blocks.some(p=>p.rows));
    return [{scope:'table',id:outer.id},{scope:'cell',id:cell.id},{scope:'table',id:cell.blocks.find(p=>p.rows).id}];
  });
  run('14',['fonts','resources']);
  run('26',['comments','revisions','bookmarks']);
  run('33',['equations']);
  run('39',['fields','controls','drawings']);
  run('47',['bibliography',{scope:'bibliography',id:'Chen19'}]);
  run('45',['charts',{scope:'charts',id:'11'},{scope:'package',dependencies:true}]);
  run('94',['diagrams']);
  assert.deepEqual(new Set(report.queries.map(q=>q.selector.scope)),new Set(docxReadScopes));
});

function sparseLengthChart(){
  const {name,bytes}=sample('45'),parts=unzipSync(bytes),part='word/charts/inspection-pressure.xml';
  const more=Array.from({length:190},(_,i)=>'<c:pt idx="'+(i+3)+'"><c:v>'+(i+103)+'</c:v></c:pt>').join('');
  const xml=Buffer.from(parts[part]).toString().replace(/<c:ser><c:idx val="1"\/>[\s\S]*?<\/c:ser>/u,series=>series
    .replace("'Review Data'!$C$2:$C$4",'#REF!')
    .replace('<c:ptCount val="3"/><c:pt idx="0"><c:v>35','<c:ptCount val="193"/><c:pt idx="0"><c:v>35')
    .replace('</c:numCache>',more+'</c:numCache>'));
  parts[part]=Buffer.from(xml);
  return {name,bytes:Buffer.from(zipSync(parts))};
}
test('AS-13 full chart points, series-specific cursors and unequal category/value counts',()=>{
  const {name,bytes}=sparseLengthChart(),s=open(name,bytes);
  const selector={scope:'charts',id:'11',plotIndex:0,seriesIndex:1};
  const summary=s.read({scope:'charts',id:'11'}).word.items[1];
  assert.equal(summary.valueCount,193);
  assert.equal(summary.values.length,8);
  assert.equal(summary.valueFormula,'#REF!');
  const read=q=>readDocxAgentView(s.ast(),q,'points');
  const {data}=collect(read,selector,2048,100);
  const full=s.read({scope:'drawings',id:'11'}).word.item.chart.plots[0].series[1];
  assert.deepEqual(data.map(chunk=>chunk.value),full.values);
  assert.deepEqual(data.map(chunk=>chunk.index),Array.from({length:193},(_,i)=>i));
  assert.equal(data.at(-1).value,292);
  assert.equal(data.at(-1).category,undefined);
  const {nextCursor}=read({...selector,limit:1}).word;
  assert.ok(nextCursor);
  for(const args of [{seriesIndex:0},{plotIndex:1},{plotIndex:undefined,seriesIndex:undefined}])
    assert.throws(()=>read({...selector,...args,cursor:nextCursor}),/续读/u);
  for(const args of [{scope:'paragraph'},{scope:'digest',id:undefined},{id:undefined},{plotIndex:undefined},{seriesIndex:undefined},
    {seriesIndex:-1},{seriesIndex:0.2},{plotIndex:10},{seriesIndex:2}])
    assert.throws(()=>read({...selector,...args}),/seriesIndex|plotIndex/u);
  check('45-193',s,[selector,{scope:'drawings',id:'11'}]);
  s.close();
});

const long='👩‍💻e\u0301甲'.repeat(900);
test('AS-13 oversized rows, drafts, comment graphemes, exact bounds, true zero and timeout',()=>{
  const {name,bytes}=sample('04'),parts=unzipSync(bytes);
  const table='<w:tbl><w:tblGrid>'+('<w:gridCol w:w="100"/>').repeat(42)+'</w:tblGrid><w:tr>'+
    Array.from({length:42},(_,i)=>'<w:tc><w:p><w:r><w:t>'+i+'中</w:t></w:r></w:p></w:tc>').join('')+'</w:tr></w:tbl>';
  parts['word/document.xml']=Buffer.from(Buffer.from(parts['word/document.xml']).toString()
    .replace('<w:body>','<w:body>'+table+'<w:p><w:r><w:t>'+long+'</w:t></w:r></w:p>'));
  const s=open(name,Buffer.from(zipSync(parts))),[t,p]=s.ast().word.blocks;
  const paragraph={scope:'paragraph',id:p.id};
  const oldCursor=s.read({...paragraph,limit:3}).word.nextCursor;
  s.apply({kind:'word.addComment',startParagraphId:p.id,endParagraphId:p.id,startOffset:0,endOffset:5,
    text:long,author:'AST',date:'2026-12-13T09:00:00Z'});
  const comment={scope:'comments',id:s.ast().word.comments[0].id,commentText:true},grid={scope:'table',id:t.id};
  check('04-oversized',s,[paragraph,comment,grid]);
  assert.throws(()=>s.read({...paragraph,cursor:oldCursor}),/续读/u);
  const boundaries=new Set([...new Intl.Segmenter('zh').segment(long)].map(x=>x.index));
  for(const word of [paragraph,comment]){
    const {data,pages}=collect(selector=>s.read(selector),word,2048,8000);
    assert.equal(data,long);
    assert.ok(pages.length>1&&pages.every(p=>boundaries.has(p.offset)));
    assert.equal(s.read({...word,limit:1}).word.text,'👩‍💻');
    assert.throws(()=>s.read({...word,offset:1}),/字符|字素/u);
    assert.throws(()=>s.read({...word,limit:8001}),/limit/u);
  }
  const rows=collect(selector=>s.read(selector),grid,2048,100);
  assert.ok(rows.pages.length>1);
  assert.deepEqual(rows.data[0].cells.map(c=>c.id),t.rows[0].cells.map(c=>c.id));
  for(const [key,minimum,maximum] of [['limit',1,100],['maxBytes',2048,8388608],['timeoutMs',1,60000]]){
    for(const bad of [minimum-1,maximum+1,minimum+.5,String(minimum)])
      assert.throws(()=>s.read({scope:'body',[key]:bad}),new RegExp(key));
    for(const ok of [minimum,maximum]){
      // A valid one-millisecond deadline can still expire on a busy worker.
      try{assert.ok(s.read({scope:'body',[key]:ok}).word.items.length)}
      catch(error){if(key!=='timeoutMs'||ok!==1||error.code!=='docx-read-timeout')throw error}
    }
  }
  const zero={scope:'search',query:'absent-f2b3162d',maxBytes:2048};
  assert.deepEqual(s.read(zero).word.items,[]);
  const events=channel('mokrew.docx.engine');
  const stall=event=>{if(event.stage==='read-query')Atomics.wait(new Int32Array(new SharedArrayBuffer(4)),0,0,5)};
  events.subscribe(stall);
  try {assert.throws(()=>s.read({...zero,timeoutMs:1}),{code:'docx-read-timeout',retryable:true})}
  finally {events.unsubscribe(stall)}
  assert.deepEqual(s.read(zero).word.items,[]);
  report.bounds={staleCursor:'rejected',characters:long.length,wideCells:rows.data[0].cells.length,
    zeroHits:0,timeout:'docx-read-timeout',retryable:true};
  s.close();
});

test('AS-13 real document_read tool pages its detail resource and denies another workspace',async()=>{
  const tmp=realpathSync(mkdtempSync(join(tmpdir(),'docx-details-'))),home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(tmp,'home');
  const project=join(tmp,'project'),foreign=join(tmp,'peer');
  mkdirSync(project);mkdirSync(foreign);
  const tree=new RunningTree(join(tmp,'runtime'));
  try {
    const {id:workspace}=await tree.dispatch('workspace.add',{path:project,name:'Details'});
    const {id:unauthorized}=await tree.dispatch('workspace.add',{path:foreign,name:'Other'});
    const call=(action,input)=>tree.dispatch(action,{workspace,...input});
    const chart=sparseLengthChart(),path=join(project,chart.name);
    writeFileSync(path,chart.bytes);
    const {id}=await call('document.open',{path,editor:true});
    const doc=(word,ws=workspace)=>call('tool.invoke',{workspace:ws,name:'document_read',input:{id,word}});
    const selector={scope:'charts',id:'11',plotIndex:0,seriesIndex:1,maxBytes:2048,limit:100};
    const values=[];
    let cursor;
    do{
      const reply=await doc({...selector,cursor});
      assert.ok(reply.ok,reply.text);
      const {content}=JSON.parse(reply.text);
      assert.equal(content.word.offset,values.length);
      values.push(...content.word.items.map(row=>row.value));
      cursor=content.word.nextCursor;
    }while(cursor);
    assert.equal(values.length,193);
    assert.deepEqual(values,[35,35,35,...Array.from({length:190},(_,i)=>103+i)]);
    const body=JSON.parse((await doc({scope:'body'})).text).content.word.items;
    const paragraphId=body[0].id;
    const text='资料校验'.repeat(1999)+'尾';
    await call('document.mode',{id,edit:true});
    const {revision}=await call('document.status',{id});
    await call('document.command',{id,revision,command:{kind:'word.setParagraph',paragraphId,runs:[{text}]}});
    const before=await call('document.status',{id});
    const request={scope:'paragraph',id:paragraphId,limit:8000,maxBytes:65536};
    const result=await doc(request);
    assert.ok(result.ok&&result.detailResource);
    const resource=result.detailResource,parts=[],seen=new Set();
    const read=(ws,token)=>call('tool.invoke',{workspace:ws,name:'file_read',input:{resource,cursor:token,maxBytes:4096}});
    do {
      assert.ok(!seen.has(cursor));
      seen.add(cursor);
      const reply=await read(workspace,cursor);
      assert.ok(reply.ok,reply.text);
      assert.ok(Buffer.byteLength(reply.text)<=4096);
      parts.push(reply.text);
      cursor=reply.page.nextCursor;
    }while(cursor);
    assert.ok(parts.length>1);
    const output=parts.join('');
    assert.equal(hash(output),hash(tree.resources.bytes(resource)));
    const full=JSON.parse(JSON.parse(output).text);
    assert.equal(full.content.word.text,text);
    assert.equal(full.content.word.complete,true);
    const deny=async attempt=>{
      const rejected=await attempt.then(r=>r.ok?null:r.text,e=>e.message);
      assert.match(rejected??'',/工作区|权限|授权|访问|会话|资源/u);
      return true;
    };
    const documentDenied=await deny(doc(request,unauthorized));
    const resourceDenied=await deny(read(unauthorized));
    assert.deepEqual(await call('document.status',{id}),before);
    assert.equal(hash(readFileSync(path)),hash(chart.bytes));
    report.detail={bytes:Buffer.byteLength(output),parts:parts.map(v=>Buffer.byteLength(v)),sha256:hash(output),
      content:hash(text),points:values.length,documentDenied,resourceDenied};
  }finally{
    await tree.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(tmp,{recursive:true,force:true});
  }
});

test('AS-13 one continuation covers nested syntax, dependency and control member arrays',()=>{
  const {name,bytes}=sample('39'),doc=open(name,bytes);
  const field=doc.ast().word.fields.find(f=>f.nestedFieldIds?.length);
  const selector={scope:'fields',id:field.id};
  const all=doc.read({...selector,limit:100}).word;
  const lists=word=>[word.items,word.syntax.items,word.dependencies.inputs.items,word.dependencies.consumers.items];
  const merged=[[],[],[],[]];
  let cursor,steps=0;
  do{
    const reply=doc.read({...selector,limit:1,maxBytes:2048,cursor});
    assert.ok(Buffer.byteLength(JSON.stringify(reply))<=2048);
    lists(reply.word).forEach((items,i)=>merged[i].push(...items));
    cursor=reply.word.nextCursor;
    assert.equal(reply.word.complete,!cursor);
    assert.ok(++steps<10);
  }while(cursor);
  assert.deepEqual(merged,lists(all));
  assert.deepEqual(merged[1].map(x=>x.kind),['text','field','text']);
  check('39-choice',doc,[{scope:'controls',id:doc.ast().word.contentControls.find(c=>c.listItems?.length).contentControlId}]);
  doc.close();
  const form=sample('06'),parts=unzipSync(form.bytes);
  const blocks=Array.from({length:80},(_,i)=>'<w:tr><w:tc><w:p><w:r><w:t>Item '+i+'</w:t></w:r></w:p></w:tc></w:tr>').join('');
  const body='<w:body><w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>'+
    '<w:sdt><w:sdtPr><w:id w:val="703"/></w:sdtPr><w:sdtContent>'+blocks+'</w:sdtContent></w:sdt></w:tbl><w:p/></w:body>';
  parts['word/document.xml']=Buffer.from(Buffer.from(parts['word/document.xml']).toString().replace(/<w:body>[\s\S]*?<\/w:body>/u,body));
  const group=open(form.name,Buffer.from(zipSync(parts)));
  const [control]=group.ast().word.contentControls;
  assert.equal(control.memberIds.length,80);
  const members=[];
  let pages=0;
  do {
    const reply=group.read({scope:'controls',id:control.contentControlId,limit:100,maxBytes:2048,cursor});
    assert.ok(Buffer.byteLength(JSON.stringify(reply))<=2048);
    const row=reply.word;
    assert.equal(row.complete,!row.nextCursor);
    assert.equal(row.control.members.offset,members.length);
    members.push(...row.control.members.items);
    cursor=row.nextCursor;
    assert.ok(++pages<100);
  }while(cursor);
  assert.deepEqual(members,control.memberIds);
  assert.ok(pages>1);
  report.nestedLists={field:{id:field.id,steps,counts:merged.map(v=>v.length)},control:{pages,members:members.length}};
  group.close();
  for(const [prefix,scope,get] of [['27','comments',s=>s.ast().word.comments.find(c=>c.replyToCommentId).replyToCommentId],
    ['94','diagrams',s=>s.read({scope:'diagrams'}).word.items[0].id],
    ['22','stories',s=>s.read({scope:'stories'}).word.items[0].id]]){
    const f=sample(prefix),s=open(f.name,f.bytes);
    check(prefix+'-detail',s,[{scope,id:get(s)}]);
    s.close();
  }
});
