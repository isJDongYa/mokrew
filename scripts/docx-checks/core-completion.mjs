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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { diagnosticDifference } from '../docx-output-audit.mjs';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';

const checkFiles = documentCheck('docx', 'core-completion');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.fixtures;
const output=checkFiles.output;
const file=n=>readdirSync(root).find(f=>f.startsWith('docx-'+n+'-')&&f.endsWith('.docx'));
const bytes=n=>readFileSync(join(root,file(n)));
const sample=n=>open(file(n),bytes(n));
const q=(s,scope,params={})=>s.read({scope,...params}).word;
const digest=s=>q(s,'digest');
const base=s=>s.ast().word.blocks;
const sha=data=>createHash('sha256').update(data).digest('hex');
const archive=(n,modify)=>{
  const parts=unzipSync(bytes(n));
  const xml='word/document.xml';
  parts[xml]=strToU8(modify(strFromU8(parts[xml]),parts));
  return open(file(n),zipSync(parts));
};
function write(name,value) {

  writeFileSync(join(output,name),value instanceof Uint8Array?value:JSON.stringify(value,null,2)+'\n');
}
function commit(s,cmd,check,label){
  const prior=s.ast();
  const status=s.state();
  const result=s.apply(cmd);
  assert.ok(result.changed,label);
  check(s);
  const after=s.ast();
  assert.equal(s.state().cursor,status.cursor+1);
  assert.ok(s.undo());assert.strictEqual(s.ast(),prior);
  assert.ok(s.redo());assert.strictEqual(s.ast(),after);
  const saved=s.save();
  write(label+'.docx',saved);
  const cold=open(status.filePath,saved);
  try {check(cold)} finally {cold.close()}
}
const p4='word:para:E0000003';
const edit=(id,text,from=0,to=from)=>({kind:'word.editTextSelection',paragraphId:id,startOffset:from,endOffset:to,text});
const batch=(...commands)=>({kind:'document.batch',commands});

const named=name=>open(name,readFileSync(join(root,name)));
const fixture=(n,hint)=>readdirSync(root).find(f=>f.startsWith('docx-'+n+'-')&&f.includes(hint)&&f.endsWith('.docx'));
const load=(n,hint)=>named(fixture(n,hint));
const fields=s=>s.ast().word.fields;
test('DOCX-K-071 convert both families independently and classify resources and unsupported markup',async()=>{
  for(const [suffix,source,target] of [['intake','transitional','strict'],['calibration','strict','transitional'],['overlay','transitional','strict']]){
    const doc=load('67',suffix);
    const baseline=doc.ast(),original=doc.serialize();
    const plan=await doc.convertConformance(target);
    assert.equal(plan.source,source);
    let bytes;
    const published=await doc.convertConformance(target,data=>{bytes=data});
    assert.deepEqual(plan,published);
    write('k071-'+suffix+'.json',plan);
    if(suffix==='overlay'){
      assert.equal(bytes,undefined);
      assert.ok(plan.parts.some(p=>p.disposition==='blocked'&&p.part==='brief.xml'));
      assert.ok(plan.issues.some(p=>p.reason==='legacy-markup'));
    }else{
      assert.equal(plan.ready,true);
      const before=unzipSync(original),after=unzipSync(bytes);
      assert.ok(plan.parts.some(p=>p.disposition==='convert'&&p.part==='brief.xml'));
      for(const part of plan.parts){
        if(part.disposition==='preserve')assert.deepEqual(after[part.part],before[part.part]);
        if(part.part.endsWith('.rels')){
          const old=source==='strict'?'http://purl.oclc.org/ooxml/officeDocument/relationships/':'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
          assert.ok(!strFromU8(after[part.part]).includes('Type="'+old));
        }
      }
      const cold=open(target+'.docx',bytes);
      assert.equal(cold.ast().word.documentFamily,target);
      assert.deepEqual(base(cold).map(p=>p.text),base(doc).map(p=>p.text));
      cold.close();
      write('k071-'+target+'.docx',bytes);
    }
    assert.strictEqual(doc.ast(),baseline);
    assert.deepEqual(doc.serialize(),original);
    doc.close();
  }
});

test('DOCX-K-186 update one bibliography source, all of its citations, and then the style without changing authored prose',async()=>{
  const doc=archive(47,(xml,parts)=>{
    const path='customXml/item1.xml';
    parts[path]=strToU8(strFromU8(parts[path]).replace('</b:Source>','<x:private xmlns:x="urn:k186">unmapped</x:private></b:Source>'));
    return xml.replace('<w:body>','<w:body><w:p><w:r><w:t>手工 (Chen, 2019)</w:t></w:r></w:p>');
  });
  const source=doc.serialize();
  write('k186-input.docx',source);
  const change={kind:'word.updateBibliographySource',sourceTag:'Chen19',property:'author',value:'Zhao'};
  for(const bad of [{sourceTag:'Unknown'},{property:'Tag'},{value:''},{authorIndex:3}]){
    const before=doc.ast();
    assert.throws(()=>doc.apply({...change,...bad}));assert.strictEqual(doc.ast(),before);
  }
  const verify=(s,style)=>{
    const b=s.ast().word.bibliography;
    const result=fields(s).map(f=>f.result);
    assert.equal(b.style,style);assert.equal(b.sources.find(i=>i.tag==='Chen19').authors[0].last,'Zhao');
    assert.deepEqual(result.slice(3,5),['Editorial archive citation','Reference preserved offline']);
    for(const i of [0,2,5])assert.match(result[i],/Zhao/u);
    assert.equal(result[0],style==='APA'?'(Zhao, 2019)':'(Zhao)');
    assert.equal(base(s)[0].text,'手工 (Chen, 2019)');
  };
  commit(doc,change,s=>verify(s,'APA'),'k186-author');
  const author=doc.serialize();
  commit(doc,{kind:'word.setBibliographyStyle',style:'MLA'},s=>verify(s,'MLA'),'k186-style');
  const style=doc.serialize();
  const audit=[await diagnosticDifference(source,author),await diagnosticDifference(author,style)];
  write('k186-diagnostics.json',audit);
  for(const stage of audit) {
    assert.deepEqual(stage.added,[]);
    assert.deepEqual(stage.removed,[]);
    assert.deepEqual(stage.inherited.filter(d=>d.part==='customXml/item1.xml').map(d=>d.xpath),
      ['/b:Sources/b:Source[1]/x:private']);
  }
  assert.equal(audit[0].saved,audit[1].source);
  assert.match(strFromU8(unzipSync(style)['customXml/item1.xml']),/unmapped/u);
  doc.close();
});

test('DOCX-K-188 mixed field refresh reports each decision without blanking opaque caches',()=>{
  const doc=archive(62,xml=>xml.replace('<w:body>','<w:body><w:p>'+
    '<w:fldSimple w:instr="QUOTE &quot;Current&quot;"><w:r><w:t>stale</w:t></w:r></w:fldSimple>'+
    '<w:fldSimple w:instr="UNKNOWN42 private"><w:r><w:t>keep this result</w:t></w:r></w:fldSimple>'+
    '<w:fldSimple w:instr="QUOTE &quot;Held&quot;" w:fldLock="true"><w:r><w:t>protected</w:t></w:r></w:fldSimple></w:p>'));
  const prior=fields(doc).map(f=>[f.instruction,f.result]);
  const expected=structuredClone(prior);
  expected[0][1]='Current';
  const command={kind:'word.refreshFields',report:true};
  const active=doc.apply(command);
  assert.ok(active.changed);
  assert.deepEqual(active.diagnostics.map(r=>r.id),fields(doc).map(f=>f.id));
  assert.deepEqual(active.diagnostics.slice(0,3).map(d=>d.reason),['field-updated','field-unsupported-or-unresolved','field-locked']);
  assert.ok(active.diagnostics.slice(3).every(d=>d.reason==='field-directive-preserved'));
  write('k188-actions.json',active.diagnostics);
  doc.undo();
  assert.deepEqual(fields(doc).map(f=>[f.instruction,f.result]),prior);
  doc.redo();
  const saved=doc.save();
  write('k188-fields.docx',saved);
  const cold=open('fields.docx',saved);
  assert.deepEqual(fields(cold).map(f=>[f.instruction,f.result]),expected);
  assert.equal(cold.apply(command).changed,false);
  cold.close();doc.close();
});

test('DOCX-K-208 isolated review aliases and presence removal with one reversible transaction',()=>{
  const doc=sample(91);
  const input=unzipSync(bytes(91));
  const original=doc.ast().word;
  const text=original.comments[0].text;
  const path=original.people.partPath;
  commit(doc,edit(base(doc)[0].id,'印'),s=>assert.deepEqual(s.ast().word.people,original.people),'k208-neighbor');
  const around=unzipSync(doc.serialize());
  for(const key of [path,'word/comments.xml'])assert.deepEqual(input[key],around[key]);
  assert.throws(()=>doc.apply({kind:'word.anonymizeReviewers'}));
  const revisionText=original.revisions.map(r=>[r.id,r.type,r.text]);
  commit(doc,{kind:'word.anonymizeReviewers',confirm:true},s=>{
    const word=s.ast().word;
    const names=word.people.records.map(r=>r.author);
    assert.deepEqual(names,['Reviewer 1','Reviewer 2']);
    assert.ok(word.people.records.every(row=>!row.presence));
    assert.equal(word.comments[0].text,text);
    assert.equal(word.comments[0].author,names[1]);
    assert.deepEqual(word.revisions.map(r=>[r.id,r.type,r.text]),revisionText);
    assert.ok(word.revisions.every(r=>r.author===names[0]));
  },'k208-aliases');
  const reopened=open('review.docx',doc.serialize());
  assert.deepEqual(reopened.preview().word.extensions,doc.preview().word.extensions);
  reopened.close();
  const clean=unzipSync(doc.serialize());
  for(const part of [path,'word/comments.xml','word/document.xml'])
    assert.doesNotMatch(strFromU8(clean[part]),/presenceInfo|Nora Lew|Inez Ramos|S-1-5-21/u);
  doc.close();
});

test('DOCX-K-167/176 keep legacy drawings and their separate previews when editing adjacent text',()=>{
  for(const [n,hint] of [[70,'archive'],[93,'survey'],[82,'vml'],[98,'wordart'],[98,'alternate-content']]){
    const start=load(n,hint);
    if(hint==='wordart')start.apply({kind:'word.insertWordArt',preset:'textArchUp',color:'#166080',text:'Gauge record'});
    if(n===93)start.apply({kind:'word.insertInk',afterParagraphId:base(start)[2].id,name:'Field route',width:80,height:34,
      brush:{color:'#285686',width:3,height:3,tip:'ellipse'},traces:[{points:[{x:1,y:4,pressure:.25},{x:65,y:12,pressure:.72}]}]});
    const input=start.save(),doc=open(n+'.docx',input);
    start.close();
    const items=s=>q(s,'drawings').items;
    const before=items(doc);
    assert.ok(before.length>0,n+' '+hint);
    if(n===70){
      const embedded=before.find(r=>r.objectKind==='embedded-object');
      assert.equal(embedded.access,'preserve');
      assert.ok(embedded.previewOnly&&embedded.previewResourceId&&embedded.objectResourceId);
    }
    if(n===93||n===70)assert.ok(before.some(row=>row.objectKind==='ink'&&row.width&&row.height&&row.name));
    write('k176-'+hint+'.json',before);
    const target=base(doc).find(p=>p.type==='paragraph'&&p.text.length>0&&!p.runs.some(r=>r.image));
    commit(doc,edit(target.id,'注'),s=>assert.deepEqual(items(s),before),'k176-'+hint);
    const a=unzipSync(input),b=unzipSync(doc.serialize());
    const files=zip=>Object.keys(zip).filter(n=>!n.endsWith('/')).sort();
    assert.deepEqual(files(a),files(b));
    for(const path of files(a))if(path!=='word/document.xml')assert.deepEqual(sha(a[path]),sha(b[path]),path);
    const branches=x=>[...strFromU8(x['word/document.xml']).matchAll(/<(?:mc:(?:Choice|Fallback)|w:(?:drawing|pict|object))\b[^>]*>/gu)].map(m=>m[0]);
    assert.deepEqual(branches(b),branches(a));
    doc.close();
  }
});

test('DOCX-K-218 selected rows, per-recipient cancellation and conflict-safe resume',async()=>{
  const denied=load(65,'protected');
  const stable=denied.ast();
  assert.throws(()=>denied.exportMailMerge({destination:'separate',report:true}),/protected/u);
  assert.strictEqual(denied.ast(),stable);denied.close();
  for(const hint of ['78-recipient','legacy']){
    const doc=load(78,hint),initial=doc.ast();
    const unavailable=initial.word.mailMergeSource.excludedRecords;
    const requested=[3,2,1,0];
    const expected=requested.filter(i=>!unavailable.includes(i));
    const req={destination:'separate',rows:requested,report:true};
    const interrupt=new AbortController();
    const part=await doc.exportMailMerge({...req,onProgress:r=>{if(r.status==='completed')interrupt.abort()}},undefined,interrupt.signal);
    assert.deepEqual(part.excluded,unavailable);
    assert.deepEqual(part.records.map(r=>r.row),expected);
    assert.deepEqual(part.records.map(r=>r.status),['completed','cancelled','cancelled']);
    const first=unzipSync(Buffer.from(part.base64,'base64'));
    const next=await doc.exportMailMerge({...req,existingNames:Object.keys(first)});
    assert.deepEqual(next.records.map(r=>r.status),['conflict','completed','completed']);
    const rest=unzipSync(Buffer.from(next.base64,'base64'));
    for(const name of Object.keys(first))assert.ok(!Object.hasOwn(rest,name));
    const all=unzipSync(Buffer.from(doc.exportMailMerge({destination:'separate',rows:requested}).base64,'base64'));
    assert.deepEqual(Object.keys(all),[...Object.keys(first),...Object.keys(rest)]);
    for(const [name,data] of Object.entries({...first,...rest})){
      const a=open(name,data),b=open(name,all[name]);
      assert.deepEqual(base(a).map(p=>p.text),base(b).map(p=>p.text));
      a.close();b.close();
    }
    const busy=await doc.exportMailMerge({...req,existingNames:Object.keys(all).map(n=>n.toUpperCase())});
    assert.ok(!busy.base64&&busy.records.every(r=>r.status==='conflict'));
    assert.strictEqual(doc.ast(),initial);
    write('k218-'+hint+'.json',[part,next,busy].map(({base64,...r})=>r));
    doc.close();
  }
});

test('DOCX-K-252 latest layout wins, failed and superseded plans release their draft',async()=>{
  const doc=sample('08');
  const before=doc.ast();
  const command={kind:'word.refreshFields'};
  const jobs=Array.from({length:10},()=>doc.scheduleWordFieldLayout(command));
  const results=await Promise.allSettled(jobs);
  assert.ok(results.slice(0,9).every(r=>r.status==='rejected'&&r.reason.name==='AbortError'));
  assert.ok(results[9].value.word.blocks.length>10);
  const complete=doc.layoutStatus();
  assert.deepEqual(complete,{started:10,cancelled:9,projected:1,published:1,pending:0});
  assert.strictEqual(doc.ast(),before);
  const stop=new AbortController();
  const job=doc.scheduleWordFieldLayout(command,undefined,stop.signal);
  await new Promise(resolve=>setImmediate(resolve));
  stop.abort();
  await assert.rejects(job,{name:'AbortError'});
  assert.equal(doc.layoutStatus().pending,0);
  const outstanding=doc.scheduleWordFieldLayout(command);
  const target=base(doc).find(p=>p.type==='paragraph'&&p.text.length>5);
  commit(doc,edit(target.id,'甲'),s=>assert.ok(base(s).find(p=>p.id===target.id).text.startsWith('甲')),'k252-input');
  await assert.rejects(outstanding);
  assert.equal(doc.layoutStatus().pending,0);
  assert.equal(doc.layoutStatus().published,1);
  write('k252-layout.json',{complete,after:doc.layoutStatus()});
  const closed=doc.scheduleWordFieldLayout(command);
  doc.close();
  await assert.rejects(closed,{code:'docx-closed'});
});

test('DOCX-K-215 read a local subdocument in isolation and reject a return edge before import',()=>{
  const main=fixture(48,'master-register'),chapter=fixture(48,'subdocument-chapter');
  const d=named(main),donor=named(chapter),content=readFileSync(join(root,chapter));
  const request={relationshipId:'rGateChapter',sourceName:chapter,base64:content.toString('base64')};
  const before=d.ast(),marker=base(donor)[1].text,id=base(d).find(p=>p.type==='paragraph').id;
  assert.throws(()=>d.previewReferencedWord({...request,sourceName:main}),/Choose/);
  const projection=d.previewReferencedWord(request);
  assert.ok(JSON.stringify(projection).includes(marker));
  assert.strictEqual(d.ast(),before);
  const insert={kind:'word.insertDocumentContent',afterParagraphId:id,sourceName:chapter,base64:request.base64};
  const parts=unzipSync(content),rels='word/_rels/document.xml.rels';
  parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>','<Relationship Id="rLoop" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/subDocument" TargetMode="External" Target="./'+main+'"/></Relationships>'));
  parts['word/document.xml']=strToU8(strFromU8(parts['word/document.xml']).replace('<w:body>','<w:body><w:p><w:subDoc r:id="rLoop"/></w:p>'));
  const base64=Buffer.from(zipSync(parts)).toString('base64');
  for(const run of [()=>d.previewReferencedWord({...request,base64}),()=>d.apply({...insert,base64})]){
    assert.throws(run,e=>e.message.includes([main,chapter,main].join(' → ')), 'cycle must identify both documents');
    assert.strictEqual(d.ast(),before);
  }
  const existing=base(d).filter(p=>p.text===marker).length;
  donor.close();
  commit(d,insert,v=>assert.equal(base(v).filter(p=>p.text===marker).length,existing+1),'215-import');
  const added=base(d).find(p=>p.text===marker&&!before.word.blocks.some(b=>b.id===p.id));
  commit(d,edit(added.id,'LOCAL '),v=>assert.ok(base(v).some(p=>p.text==='LOCAL '+marker)),'215-independent');
  assert.equal(sha(content),sha(readFileSync(join(root,chapter))));
  d.close();
});

test('DOCX-K-104/105 move bookmarked paragraphs and transfer them with a list, hyperlink, picture and table',async()=>{
  const {docxClipboardFragment}=await installed('growth.document.docx/dist/engine/docxRuntime/ast/clipboardFragment.js');
  const {wordPasteCommands,rememberWordFragment}=await installed('growth.document.docx/dist/ui/word-clipboard.js');
  const src=load(46,'clipboard-source'),[a,b,c]=base(src);
  const mark={kind:'word.insertBookmark',name:'Cedar',startParagraphId:a.id,startOffset:0,endParagraphId:b.id,endOffset:b.text.length};
  const href='https://example.org/cedar';
  const fileName='docx-72-berth-route.png',png=readFileSync(join(root,fileName));
  src.apply(batch({kind:'word.editTextSelection',paragraphId:a.id,startOffset:0,endOffset:a.text.length,
    styleMode:'source',runs:[{text:a.text,href,format:{bold:true,color:'C92141'}}]},mark));
  const move={kind:'word.moveParagraphs',paragraphIds:[a.id,b.id],targetParagraphId:c.id};
  for(const position of ['after','before'])commit(src,{...move,position},d=>{
    const paragraphs=base(d);
    assert.equal(paragraphs[position==='after'?0:2].text,c.text);
    const item=d.ast().word.bookmarks.find(m=>m.name===mark.name);
    assert.equal(item.startParagraphId,a.id);assert.equal(item.endParagraphId,b.id);
    assert.equal(item.endOffset,b.text.length);
  },'105-'+position);
  src.apply(batch(
    {kind:'word.editList',action:'set',scope:'selected',startParagraphId:a.id,endParagraphId:b.id,listType:'number'},
    {kind:'word.pasteTable',afterParagraphId:b.id,text:'Dock\tCount\nA\t17'},
    {kind:'word.insertImage',paragraphId:b.id,offset:2,width:42,height:36,fileName,mimeType:'image/png',base64:png.toString('base64')}));
  const original=src.ast();
  assert.throws(()=>src.apply({...move,position:'before',targetParagraphId:a.id}));
  assert.strictEqual(src.ast(),original);
  const range={start:{paragraphId:a.id,offset:0},end:{paragraphId:c.id,offset:c.text.length}};
  const fragment=docxClipboardFragment(src.ast(),range,n=>src.readPreviewResource(n).bytes);
  assert.ok(fragment?.tables.length);assert.equal(fragment.images.length,1);assert.equal(fragment.marks.length,1);
  const html=rememberWordFragment('<p>fallback</p>',async()=>fragment);
  src.close();
  for(const mode of ['source','destination','plain']){
    const dest=load(46,'input-clipboard'),[p,r]=base(dest);
    dest.apply({...mark,startParagraphId:r.id,endParagraphId:r.id,endOffset:1});
    const selection={paragraphId:p.id,startOffset:0,endOffset:p.text.length};
    const commands=await wordPasteCommands({plain:[a.text,b.text,'Dock\tCount','A\t17',c.text].join('\n'),html},mode,selection,dest.ast().word.styleSheet.styles,false,[mark.name]);
    const plain=mode==='plain';
    commit(dest,batch(...commands),d=>{
      const paragraphs=base(d).filter(p=>p.type==='paragraph');
      assert.equal(paragraphs[0].text,a.text);assert.equal(paragraphs[1].text,b.text);
      assert.equal(Boolean(paragraphs[1].numberingId),!plain);
      assert.equal(Boolean(paragraphs[0].runs.some(r=>r.color?.endsWith('C92141'))),mode==='source');
      assert.equal(Boolean(paragraphs[0].runs.some(r=>r.href===href)),!plain);
      const table=base(d).find(p=>p.type==='table'),image=paragraphs[1].runs.find(r=>r.image)?.image;
      assert.equal(Boolean(table),!plain);assert.equal(Boolean(image),!plain);
      const marks=d.ast().word.bookmarks;
      assert.equal(marks.length,plain?1:2);
      if(plain){assert.equal(paragraphs[2].text,'Dock\tCount');return}
      assert.equal(table.rows[1].cells[1].blocks[0].text,'17');
      assert.equal(sha(d.readPreviewResource(image.resourceId).bytes),sha(png));
      assert.equal(marks.find(m=>m.name==='Cedar_1').endParagraphId,paragraphs[1].id);
    },'104-'+mode);
    dest.close();
  }
});

const lookup=(d,prefix)=>base(d).find(b=>b.text?.startsWith(prefix));
const pagination=(d,page)=>({count:125,paragraphs:Object.fromEntries(base(d).filter(b=>b.type==='paragraph').map((b,i)=>{
  const physical=page(b,i);return [b.id,{physical,label:String(physical),section:1,sectionPages:125}];
}))});
const entries=(d,index=0)=>{
  const group=d.ast().word.contentsTables[index];
  return group.paragraphIds.flatMap(id=>{
    const block=base(d).find(b=>b.id===id);
    return block?.text?.trim()?[block.text.trim().split('\t')]:[];
  });
};
function liveLinks(d){
  const {fields,bookmarks}=d.ast().word;
  const pages=fields.filter(f=>f.instruction.startsWith('PAGEREF'));
  assert.ok(pages.length);
  for(const field of pages){
    const name=field.instruction.split(/\s+/u)[1];
    const mark=bookmarks.find(m=>m.name===name);
    assert.ok(mark&&base(d).some(p=>p.id===mark.startParagraphId));
  }
}
test('DOCX-K-184 page-only refresh leaves labels intact, a rebuild reflects changed heading levels once',()=>{
  const d=sample(51);
  const refresh=(scope,number)=>({kind:'word.updateHeadingContents',scope,tableId:d.ast().word.contentsTables[0].id,
    pagination:pagination(d,(p,i)=>i%2?number:number+1)});
  d.apply(refresh('all',8));
  const old=entries(d),heading=base(d).find(p=>p.styleId==='Heading1'),newOne=lookup(d,'Before making'),demote=base(d).find(p=>p.styleId==='Heading2'&&p.text.startsWith('Notify shift'));
  const label='Long heading '+('水闸运行记录 '.repeat(18)).trim();
  assert.equal(old.length,4);
  const change=(p,styleId)=>({kind:'word.setParagraphFormat',paragraphId:p.id,paragraphFormat:{styleId}});
  d.apply(batch(edit(heading.id,label,0,heading.text.length),change(newOne,'Heading2'),change(demote,'Normal')));
  commit(d,refresh('pages',99),s=>{
    const now=entries(s);
    assert.deepEqual(now.map(row=>row[0]),old.map(row=>row[0]));
    assert.ok(now.every(row=>['99','100'].includes(row[1])));
  },'184-pages');
  commit(d,refresh('all',99),s=>{
    const now=entries(s);
    assert.ok(now.some(([name])=>name===label));
    assert.ok(now.some(([name])=>name===newOne.text));
    assert.ok(!now.some(([name])=>name===demote.text));
    liveLinks(s);
  },'184-full');
  const count=d.ast().word.bookmarks.length;
  d.apply(refresh('all',99));
  assert.equal(d.ast().word.bookmarks.length,count);
  liveLinks(d);
  d.close();
});

test('DOCX-K-185 duplicate XE references on the same page compact, deleting one leaves all other targets',()=>{
  const d=sample(49);
  const paragraphs=['Canal permissions','Channel entry','Floodgate protocols'].map(label=>lookup(d,label));
  const label='Cedar sluice';
  const refresh=()=>({kind:'word.refreshFields',fieldIds:[d.ast().word.fields.find(f=>f.instruction.startsWith('INDEX')).id],
    pagination:pagination(d,p=>p.id===paragraphs[2].id?13:8)});
  const inspect=s=>s.ast().word.fields.find(f=>f.instruction.startsWith('INDEX')).result.split(/[\n\r]/u).find(l=>l.includes(label));
  d.apply(batch(...paragraphs.map(p=>({kind:'word.markIndexEntry',paragraphId:p.id,offset:p.text.length,entry:label}))));
  commit(d,refresh(),s=>{
    const line=inspect(s);
    assert.deepEqual(line.match(/\d+/gu),['8','13']);
  },'185-index');
  const fields=s=>s.ast().word.fields.filter(f=>f.instruction.includes(label));
  const target=fields(d).find(f=>f.paragraphId===paragraphs[2].id);
  commit(d,batch({kind:'word.deleteField',fieldId:target.id},{...refresh(),fieldIds:undefined}),s=>{
    assert.deepEqual(inspect(s).match(/\d+/gu),['8']);
    assert.equal(fields(s).length,2);
    for(const f of fields(s))assert.ok(q(s,'paragraph',{id:f.paragraphId}).text);
  },'185-remove');
  d.close();
});

test('DOCX-K-183/185 insert an additional image, move the reset caption and rebuild SEQ, REF and the linked list of figures',()=>{
  const d=sample(52);
  const caption=(p,name)=>{const media=p.runs.find(r=>r.image).image;
    return {kind:'word.insertCaption',paragraphId:p.id,objectId:media.drawingId,objectKind:media.drawingKind==='chart'?'chart':'picture',
      label:'Figure',text:name,placement:'after'}};
  const images=base(d).filter(p=>p.runs?.some(r=>r.image?.drawingId));
  d.apply(batch(...images.map((p,i)=>caption(p,i?'Last device':'First device'))));
  const reference=lookup(d,'For the inspection'),fields=(s,op)=>s.ast().word.fields.filter(f=>f.instruction.startsWith(op+' '));
  const target=fields(d,'SEQ').at(-1);
  d.apply({kind:'word.insertCaptionReference',paragraphId:reference.id,offset:reference.text.length,captionFieldId:target.id});
  const first=lookup(d,'Figure 4');
  d.apply({kind:'word.insertParagraph',afterParagraphId:first.id,text:'Middle device anchor'});
  const id=lookup(d,'Middle device anchor').id,fileName='docx-72-berth-route.png';
  d.apply({kind:'word.insertImage',paragraphId:id,offset:0,width:44,height:26,fileName,mimeType:'image/png',
    base64:readFileSync(join(root,fileName)).toString('base64')});
  d.apply(caption(lookup(d,'Middle device anchor'),'Middle device'));
  const previous=lookup(d,'Figure 3'),heading=lookup(d,'Cabinet position');
  const move={kind:'word.moveParagraphs',paragraphIds:[heading.id,previous.id],targetParagraphId:first.id,position:'after'};
  const refresh={kind:'word.refreshFields',fieldIds:[...fields(d,'SEQ'),...fields(d,'REF')].map(f=>f.id)};
  commit(d,batch(move,refresh),s=>{
    assert.deepEqual(fields(s,'SEQ').map(f=>f.result),['1','3','4','5']);
    const [ref]=fields(s,'REF');
    assert.match(ref.result,/Figure 5.*Last device/u);
    const mark=s.ast().word.bookmarks.find(m=>'#'+m.name===ref.href);
    assert.equal(mark.startParagraphId,fields(s,'SEQ').at(-1).paragraphId);
  },'183-renumber');
  commit(d,{kind:'word.insertHeadingContents',afterParagraphId:base(d)[0].id,
    contentsOptions:{caption:'Figure',hyperlinks:true},pagination:pagination(d,(_p,i)=>i+1)},s=>{
    const rows=entries(s);
    assert.equal(rows.length,4);
    assert.match(rows.at(-1)[0],/Last device/u);
    liveLinks(s);
  },'185-figures');
  d.close();
});

const drawings=d=>base(d).filter(b=>b.drawingKind);
const shape=(d,id)=>drawings(d).find(b=>b.drawingId===id);
const imagePatch=(drawingId,patch)=>({kind:'word.setImageProperties',drawingId,...patch});
test('DOCX-K-163 three frames, a single rich story, one deletion across different paragraph fragments',()=>{
  const d=sample(71),story=s=>shape(s,'71').box.paragraphs.map(p=>p.text);
  const original=story(d);
  const three=batch({kind:'word.setTextBoxText',drawingId:'73',text:''},{kind:'word.linkTextBoxes',drawingId:'71',targetDrawingId:'73'});
  commit(d,three,s=>{
    assert.deepEqual(drawings(s).map(b=>[b.box.story,b.box.sequence]),[[7,0],[7,1],[7,2]]);
    assert.deepEqual(story(s),original);
  },'163-chain');
  const split={kind:'word.editTextBoxParagraph',drawingId:'71',paragraphIndex:0,startOffset:0,endOffset:0,split:true,text:''};
  const change={...split,split:false,text:'Additional linked paragraph'};
  commit(d,batch(split,change),s=>assert.deepEqual(story(s),[change.text,...original]),'163-insert');
  const expected=[change.text,original[0].slice(0,4)+original[3].slice(8),original[4]];
  commit(d,{...change,paragraphIndex:1,endParagraphIndex:4,startOffset:4,endOffset:8,text:''},
    s=>assert.deepEqual(story(s),expected),'163-join');
  const start=d.ast();
  assert.throws(()=>d.apply({...change,drawingId:'73'}));
  assert.throws(()=>d.apply({...change,endParagraphIndex:10}));
  assert.strictEqual(d.ast(),start);
  d.close();
});
function corners(x,y,w,h,angle){
  const radians=angle*Math.PI/180,c=Math.cos(radians),s=Math.sin(radians);
  return [[-1,-1],[1,-1],[1,1],[-1,1]].map(([u,v])=>
    [x+(u*w*c-v*h*s)/2,y+(u*w*s+v*h*c)/2].map(n=>Math.round(n*100)/100));
}
test('DOCX-K-164 nonzero nested origin and rotated frame yield the same four corners after ungrouping',()=>{
  for(const n of [75,97]){
    const d=n===75?load(75,'gantry'):sample(97),group=s=>drawings(s).find(p=>p.group);
    if(n===97)d.apply({kind:'word.groupShapes',drawingIds:['970','971']});
    const drawingId=group(d).drawingId;
    commit(d,imagePatch(drawingId,{placement:'floating',horizontalOffset:100,verticalOffset:110,rotation:90}),s=>{
      const drawing=group(s);
      assert.equal(drawing.horizontalOffset,100);assert.equal(drawing.verticalOffset,110);
      assert.equal(drawing.group.items[0].rotation,90);
    },'164-'+n+'-rotate');
    const {width,height,group:{items:[root]}}=group(d),padding=root.padding;
    const target=root.items.map(p=>{
      const w=p.width*width/padding.width,h=p.height*height/padding.height;
      const dx=(p.x-padding.x)*width/padding.width+w/2-width/2;
      const dy=(p.y-padding.y)*height/padding.height+h/2-height/2;
      return corners(100+width/2-dy,110+height/2+dx,w,h,p.rotation+90);
    });
    commit(d,{kind:'word.ungroupShapes',drawingId},s=>{
      assert.deepEqual(drawings(s).map(p=>corners(p.horizontalOffset+p.width/2,p.verticalOffset+p.height/2,
        p.width,p.height,p.rotation??p.group.items[0].rotation)),target);
    },'164-'+n+'-ungroup');
    write('164-'+n+'-corners',target);
    d.close();
  }
  const locked=archive(97,xml=>xml.replace(/<([\w.-]+):cNvSpPr\/>/u,'<$1:cNvSpPr><a:spLocks noGrp="1" noRot="1"/></$1:cNvSpPr>'));
  const initial=locked.ast();
  assert.throws(()=>locked.apply({kind:'word.groupShapes',drawingIds:['970','971']}),/锁定/u);
  assert.throws(()=>locked.apply(imagePatch('970',{rotation:90})),/rotated/u);
  assert.strictEqual(locked.ast(),initial);locked.close();
});
test('DOCX-K-165 geometry and styles remain independent; retain the unknown extensions and connectors',()=>{
  const marker='<a:extLst><a:ext uri="urn:cedar:shape"><e:record xmlns:e="urn:cedar" key="92"/></a:ext></a:extLst>';
  const d=archive(92,xml=>xml.replace(/<\/[\w.-]+:spPr>/u,marker+'$&'));
  const original=shape(d,'920').geometryDetail,custom=shape(d,'921').geometryDetail,connector=shape(d,'922').geometryDetail;
  commit(d,imagePatch('920',{shapeAdjustment:{handle:0,values:{adj1:45000}}}),s=>{
    const detail=shape(s,'920').geometryDetail;
    assert.notDeepEqual(detail.paths,original.paths);
    assert.notDeepEqual(detail.textBounds,original.textBounds);
    assert.equal(detail.adjustments[0].formula,'val 45000');
  },'165-adjust');
  const adjusted=shape(d,'920').geometryDetail;
  commit(d,batch(...['920','921'].map(id=>imagePatch(id,{shapeOutline:{width:3,color:'#247135'}}))),s=>{
    for(const id of ['920','921']){
      assert.equal(shape(s,id).strokeWidth,38100);
      assert.equal(shape(s,id).stroke,'#247135');
    }
    assert.deepEqual(shape(s,'920').geometryDetail,adjusted);
    assert.deepEqual(shape(s,'921').geometryDetail,custom);
    assert.deepEqual(shape(s,'922').geometryDetail,connector);
  },'165-stroke');
  assert.ok(strFromU8(unzipSync(d.serialize())['word/document.xml']).includes(marker));
  d.close();
});

test('DOCX-K-117 preserve adjacent formatted runs through middle-of-run typing',()=>{
  const doc=named('docx-04-multilingual-formatting.docx');
  const paragraph=s=>base(s).find(p=>p.id===p4);
  const p=paragraph(doc),pos=p.text.indexOf('Bold')+1;
  assert.ok(pos>0&&p.runs.length>=4);
  const expected=p.text.slice(0,pos)+'续写'+p.text.slice(pos);
  const formats=s=>paragraph(s).runs.map(({text,bold,italic,underline})=>({text,bold,italic,underline}));
  const before=formats(doc);
  const after=before.map(run=>({...run,text:run.text.replace('Bold','B续写old')}));
  const result=doc.apply(edit(p.id,'续写',pos));
  assert.deepEqual(result.changedNodeIds,[p.meta.nodeId]);
  assert.deepEqual(result.positionChanges,[{kind:'text',paragraphId:p.id,start:pos,end:pos,inserted:2}]);
  assert.ok(Object.isFrozen(result.positionChanges)&&Object.isFrozen(result.changedParts));
  assert.equal(paragraph(doc).text,expected);
  assert.equal(paragraph(doc).runs.at(-1),p.runs.at(-1));
  assert.deepEqual(formats(doc),after);
  assert.ok(doc.undo());assert.deepEqual(formats(doc),before);
  assert.ok(doc.redo());assert.deepEqual(formats(doc),after);
  const saved=doc.save(),cold=open('inline.docx',saved);
  assert.deepEqual(formats(cold),after);
  write('k117-inline.docx',saved);
  cold.close();doc.close();
});
