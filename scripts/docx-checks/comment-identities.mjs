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
const checkFiles = documentCheck('docx', 'comment-identities');
// WM-24/MX-043/046/047/048/049. All fixtures are read-only; malformed cases
// change only local byte copies. Agent assertions use the session AST reader.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {outputAudit} from '../docx-output-audit.mjs';
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const audit=outputAudit();
const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx'),out=checkFiles.output;
const names={D001:'comparison-31-native-book-fold-reverse.docx',D038:'docx-27-spillway-relay-comment-threads.docx',
  D067:'docx-43-east-canal-shift-register.docx',D137:'docx-91-reviewer-presence-register.docx'};
const main='word/document.xml',comments='word/comments.xml',ids='word/commentsIds.xml',numbers='word/numbering.xml';
const cid='http://schemas.microsoft.com/office/word/2016/wordml/cid';
const date='2026-12-16T04:05:06Z',author='Review Test',hash=data=>createHash('sha256').update(data).digest('hex');
const read=key=>readFileSync(join(input,names[key]));
const log={tree:buildId(),sources:Object.fromEntries(Object.keys(names).map(k=>[k,hash(read(k))])),
  successes:[],refused:[],saved:[],anchors:[],diagnostics:[],numbering:[],identities:[]};
if(out)mkdirSync(out,{recursive:true});
after(async()=>{
  const records=await audit.report();
  assert.deepEqual(records.map(r=>r.saved),log.saved.map(row=>row.sha256));
  for(const row of records){
    assert.deepEqual(row.added,[],row.name+' introduced a new schema diagnostic');
    assert.deepEqual(row.removed,[],row.name+' lost an inherited schema diagnostic');
    const created={'D001-split':comments,'point-range':comments,resolved:'word/commentsExtended.xml','D038-local-task':'word/tasks.xml'}[row.name];
    if(created){
      assert.ok(row.parts.some(p=>p.path===created&&p.status==='created'));
      const links=row.parts.find(p=>p.path==='word/_rels/document.xml.rels');
      assert.equal(links.status,'rewritten');
      assert.equal(links.links.length,1);
      assert.ok(!links.links[0].prior&&links.links[0].final);
    }
  }
  if(out)writeFileSync(join(out,'provenance.json'),JSON.stringify({tree:log.tree,records},null,2)+'\n');
  for(const key in names)assert.equal(hash(read(key)),log.sources[key]);
  if(out)writeFileSync(join(out,'identities.json'),JSON.stringify(log,null,2)+'\n');
});
const variant=(bytes,patch)=>{
  const parts=unzipSync(bytes);
  for(const [part,edit] of Object.entries(patch)){
    const before=strFromU8(parts[part]),after=edit(before);
    assert.notEqual(after,before,part);
    parts[part]=strToU8(after);
  }
  return zipSync(parts);
};
const state=s=>s.ast().word;
const item=(s,id)=>state(s).comments.find(c=>c.id===id);
const detail=(s,id)=>s.read({scope:'comments',id}).word.comment;
const add=(a,b,c,d)=>({kind:'word.addComment',startParagraphId:a,startOffset:b,endParagraphId:c,endOffset:d,text:'Review',author,date});
const remove=commentId=>({kind:'word.deleteComment',commentId});
const reply=commentId=>({kind:'word.replyComment',commentId,author,date,text:'Review response'});
const stamp=(paragraphId,offset,text)=>({kind:'word.editTextSelection',paragraphId,startOffset:offset,endOffset:offset,text});
function change(s,command){
  const before=s.ast(),prior=s.state(),result=s.apply(command),after=s.ast();
  assert.ok(result.changed);
  assert.equal(s.undo(),true);assert.strictEqual(s.ast(),before);
  assert.equal(s.redo(),true);assert.strictEqual(s.ast(),after);
  audit.command(s,command,prior,result);
  log.successes.push({kind:command.kind,parts:result.changedParts,undo:true,redo:true});
}
function rejected(s,command,pattern){
  const before=s.ast(),history=s.historyUsage(),bytes=hash(s.serialize());
  let reason;
  assert.throws(()=>s.apply(command),err=>{reason=err.message;return pattern.test(reason)});
  assert.strictEqual(s.ast(),before);assert.deepEqual(s.historyUsage(),history);assert.equal(hash(s.serialize()),bytes);
  log.refused.push({kind:command.kind,reason});
}
function save(s,bytes,name,verify){
  verify(s);
  const prior=s.state(),saved=s.save();
  audit.save(s,bytes,saved,name,prior);s.close();
  if(out)writeFileSync(join(out,name+'.docx'),saved);
  const cold=open(name+'.docx',out?readFileSync(join(out,name+'.docx')):saved);
  verify(cold);
  const before=unzipSync(bytes),after=unzipSync(saved);
  const parts=[...new Set([...Object.keys(before),...Object.keys(after)])].filter(p=>!before[p]||!after[p]||hash(before[p])!==hash(after[p])).sort();
  log.saved.push({name,parts,sha256:hash(saved)});
  return {cold,bytes:saved,parts,xml:strFromU8(after[main])};
}
function issue(s,part,code){
  const problem=state(s).partDiagnostics?.find(d=>d.part===part&&d.code===code);
  assert.ok(problem,code);
  const agent=s.read({scope:'package',id:part}).word.part;
  assert.ok(agent.diagnostics.some(d=>d.code===code));
  log.diagnostics.push(problem);
}
const span=c=>[c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset,c.referenceParagraphId,c.referenceOffset];
function anchor(s,id,start,left,end,right,kind='range',ref=end,offset=right){
  const c=item(s,id),agent=detail(s,id);
  for(const x of [c,agent]){
    assert.equal(x.anchorKind,kind);
    assert.deepEqual(span(x),[start,left,end,right,ref,offset]);
  }
  assert.equal(agent.durableId,c.durableId);
  assert.equal(agent.commentParagraphId,c.commentParagraphId);
  log.anchors.push({id,kind,span:span(c),commentParagraphId:c.commentParagraphId,durableId:c.durableId});
}
const source=read('D038'),body='word:para:27000105',second='word:para:7B000017';
const boundary=kind=>'<w:'+kind+' w:id="42"/>';
const start=boundary('commentRangeStart'),end=boundary('commentRangeEnd'),reference=boundary('commentReference');
test('WM-24 recovers a reference-only point, one-sided anchors, and diagnoses invalid combinations',()=>{
  const forms=[
    ['point',xml=>xml.replace(start,'').replace(end,''),undefined,73],
    ['single-marker',xml=>xml.replace(end,''),'unpaired-comment',25],
    ['single-marker',xml=>xml.replace(start,''),'unpaired-comment',73],
    ['unresolved',xml=>xml.replace(reference,''),'missing-comment-reference'],
    ['range',xml=>xml.replace(start,start+start),'duplicate-comment-marker'],
    ['range',xml=>xml.replace(reference,reference+reference),'duplicate-comment-marker'],
    ['range',xml=>xml.replace(start,'TEMP_BOUNDARY').replace(end,start).replace('TEMP_BOUNDARY',end),'reversed-comment-range'],
    ['range',xml=>xml.replace(start,'<w:commentRangeStart/>'+start),'missing-comment-id'],
    ['range',xml=>xml.replace(reference,reference+'<w:commentReference w:id="666"/>'),'missing-comment'],
  ];
  for(const [kind,transform,code,point] of forms){
    const data=variant(source,{[main]:transform}),s=open('combination.docx',data);
    if(code)issue(s,main,code);
    else assert.deepEqual(state(s).partDiagnostics??[],[]);
    assert.equal(item(s,'42').anchorKind,kind);
    if(point!==undefined)anchor(s,'42',body,point,body,point,kind,body,73);
    if(kind==='unresolved')assert.equal(item(s,'42').referenceParagraphId,undefined);
    assert.equal(hash(s.serialize()),hash(data));
    s.close();
  }
});

test('MX-046 binds only valid, unique comment IDs and refuses unsafe deletion',()=>{
  const old='7D27002A',paraId='2700B2A1';
  const malformed=[
    ...['0','00000000','7FFFFFFF','80000000','FFFFFFFF','000000001','2147483646','0000000X'].map(value=>
      [x=>x.replace(old,value),'invalid-comment-durable-id',true]),
    [x=>x.replace(old,'7d27005a'),'duplicate-comment-durable-id',true],
    [x=>x.replace('2700B5A0',paraId),'duplicate-comment-id-mapping',true],
    [x=>x.replace(paraId,'77007000'),'orphan-comment-id',false],
  ];
  for(const [edit,code,deny] of malformed){
    const data=variant(source,{[ids]:edit}),s=open('identity.docx',data);
    issue(s,ids,code);
    assert.equal(item(s,'42').durableId,undefined);assert.equal(detail(s,'42').durableId,undefined);
    if(deny)rejected(s,remove('42'),/Invalid DOCX comment|Ambiguous DOCX comment/u);
    assert.equal(hash(s.serialize()),hash(data));
    s.close();
  }
  for(const key of ['00000001','00000010','7ffffffe']){
    const data=variant(source,{[ids]:xml=>xml.replace(old,key)}),s=open('identity.docx',data);
    assert.equal(detail(s,'42').durableId,key.toUpperCase());
    assert.equal(detail(s,'42').commentParagraphId,paraId);
    change(s,stamp(body,0,'+'));
    const record=save(s,data,'id-'+key,current=>{
      const result=state(current).comments.map(c=>[c.commentParagraphId,c.durableId]);
      assert.equal(result.length,7);
      for(const i of [0,1])assert.equal(new Set(result.map(x=>x[i])).size,7);
      assert.equal(detail(current,'42').durableId,key.toUpperCase());
    });
    assert.deepEqual(record.parts,[main]);
    log.identities.push({value:key,read:detail(record.cold,'42').durableId,paraId});
    record.cold.close();
  }
});

function numbered(entries){
  return variant(source,{[numbers]:text=>{
    let xml=text.replace('<w:numbering ','<w:numbering xmlns:c="'+cid+'" xmlns:x="urn:foreign" ');
    for(const [index,value] of entries.entries()){
      const tag='<w:num w:numId="'+(index+1)+'"';
      assert.ok(xml.includes(tag));
      xml=xml.replace(tag,tag+' '+(index===8?'x':'c')+':durableId="'+value+'"');
    }
    return xml;
  }});
}
test('MX-047/048 parse numbering-host IDs apart from comment IDs and preserve original lexical forms',()=>{
  const values=['7D27002A','2147483645','00000001','7ffffffe','+11','00000010','12345678','80000000','42'];
  const bytes=numbered(values),s=open('numbering.docx',bytes);
  const verify=current=>{
    const rows=state(current).numbering.instances.slice(0,values.length);
    const decoded=rows.map(({id,durableId,durableIdEncoding,durableIdValue,durableIdHexCandidate})=>
      [id,durableId,durableIdEncoding,durableIdValue,durableIdHexCandidate]);
    assert.deepEqual(decoded.map(r=>r[1]),[...values.slice(0,-1),undefined]);
    assert.deepEqual(decoded.map(r=>r[2]),['hex','decimal','decimal','hex','decimal','ambiguous','ambiguous','decimal',undefined]);
    assert.deepEqual(decoded.map(r=>r[3]),[0x7D27002A,2147483645,1,2147483646,11,10,12345678,80000000,undefined]);
    assert.equal(decoded[5][4],16);assert.equal(decoded[6][4],0x12345678);
    assert.equal(detail(current,'42').durableId,values[0]);
    return decoded;
  };
  log.numbering=verify(s);
  change(s,stamp(body,0,'test'));
  const record=save(s,bytes,'numbering-valid',verify);
  assert.deepEqual(record.parts,[main]);record.cold.close();
});

test('MX-047/048 reject invalid, duplicate and detached numbering identities, never borrowing comment IDs',()=>{
  for(const value of ['00000000','7FFFFFFF','8000000A','FFFFFFFF','A1','-2','2147483647','2147483648','99999999999999999','3.5','1e6']){
    const data=numbered([value]),s=open('bad-num.docx',data);
    issue(s,numbers,'invalid-numbering-durable-id');
    assert.equal(state(s).numbering.instances[0].durableId,undefined);
    assert.equal(hash(s.serialize()),hash(data));s.close();
  }
  for(const [a,b] of [['00ABCDEF','00abcdef'],['123','+0123'],['0000000A','10']]){
    const data=numbered([a,b]),s=open('duplicate.docx',data);
    issue(s,numbers,'duplicate-numbering-durable-id');
    assert.ok(state(s).numbering.instances.slice(0,2).every(i=>!i.durableId));
    assert.equal(hash(s.serialize()),hash(data));s.close();
  }
  for(const value of ['0000001A','22']){
    const data=variant(numbered([value]),{[numbers]:xml=>xml.replace(/(<w:num w:numId="1"[^>]*><w:abstractNumId w:val=")\d+/u,'$199999')});
    const s=open('orphan.docx',data);
    issue(s,numbers,'orphan-numbering-durable-id');
    assert.equal(state(s).numbering.instances[0].durableId,undefined);
    assert.equal(hash(s.serialize()),hash(data));s.close();
  }
});

test('MX-043 D001 authored paragraph ID and D038 three persistent anchors survive separate split and merge saves',()=>{
  for(const key of ['D001','D038']){
    const data=read(key),s=open(names[key],data);
    const simple=key==='D001';
    const paragraph=simple?'word:para:31A00001':body,cut=simple?5:30;
    const original=state(s).blocks.find(b=>b.id===paragraph).text;
    if(simple)change(s,add(paragraph,2,paragraph,10));
    const targets=simple?[state(s).comments[0].id]:['42','43','44'];
    const map=current=>targets.map(id=>{const c=item(current,id);return [id,c.commentParagraphId,c.durableId,c.replyToCommentId,c.author]});
    const initial=map(s),left=simple?2:25,right=simple?10:73;
    if(!simple)assert.equal(new Set(initial.map(c=>c[2])).size,3);
    change(s,{kind:'word.splitAtSelection',paragraphId:paragraph,startOffset:cut,endOffset:cut,newParagraphId:second});
    const split=save(s,data,key+'-split',current=>{
      assert.deepEqual(map(current),initial);
      const blocks=state(current).blocks,index=blocks.findIndex(b=>b.id===paragraph);
      assert.equal(blocks[index+1].id,second);
      assert.equal(blocks[index].text,original.slice(0,cut));
      assert.equal(blocks[index+1].text,original.slice(cut));
      for(const id of targets)anchor(current,id,paragraph,left,second,right-cut);
    });
    assert.ok(split.xml.includes('w14:paraId="7B000017"'));
    change(split.cold,{kind:'word.joinParagraphs',paragraphId:paragraph,nextParagraphId:second});
    const joined=save(split.cold,split.bytes,key+'-joined',current=>{
      assert.deepEqual(map(current),initial);
      const blocks=state(current).blocks;
      assert.equal(blocks.some(b=>b.id===second),false);
      assert.equal(blocks.find(b=>b.id===paragraph).text,original);
      for(const id of targets)anchor(current,id,paragraph,left,paragraph,right);
    });
    assert.deepEqual(joined.parts,[main]);
    assert.ok(!joined.xml.includes('w14:paraId="7B000017"'));
    joined.cold.close();
  }
});
const r=t=>'<w:r><w:t>'+t+'</w:t></w:r>';
const p=(id,runs)=>'<w:p w14:paraId="'+id+'">'+runs+'</w:p>';
const rev='<w:ins w:id="140" w:author="A" w:date="'+date+'">'+r('ins')+'</w:ins><w:del w:id="141" w:author="B" w:date="'+date+'"><w:r><w:delText>old</w:delText></w:r></w:del>';
const block='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2820"/></w:tblGrid><w:tr w14:paraId="6AFF0101"><w:tc>'+
  p('6AFF0102',r('ABCD'))+p('6AFF0103',r('EFGH'))+'</w:tc></w:tr></w:tbl>'+p('6AFF0104',r('12')+rev+r('34'));
const tableSource=()=>variant(source,{[main]:xml=>xml.replace('<w:body>','<w:body>'+block)});
const pos=i=>'word:para:6AFF010'+i;
const shape=(xml,id)=>['commentRangeStart','commentRangeEnd','commentReference'].map(tag=>xml.split('<w:'+tag+' w:id="'+id+'"').length-1);
function verifyRow(s){
  const table=state(s).blocks[0],row=table.rows[0];
  assert.equal(row.paraId,'6AFF0101');
  const actual=s.read({scope:'table',id:table.id}).word.items[0];
  assert.equal(actual.id,row.id);
  assert.equal(actual.paraId,row.paraId);
  assert.equal(row.cells[0].blocks[0].id,pos(2));
  assert.equal(row.cells[0].blocks[1].id,pos(3));
  return {table:table.id,row:row.id,paraId:row.paraId,cell:row.cells[0].id};
}
test('WM-24/MX-043 table anchor endpoints, native row ID, inherited replies, and branch deletion',()=>{
  const bytes=tableSource(),s=open('table.docx',bytes),row=verifyRow(s);
  log.row=row;
  const map=current=>state(current).comments.slice(0,7).map(c=>[c.id,c.author,c.commentParagraphId,c.durableId,c.replyToCommentId]);
  const old=map(s);
  change(s,add(pos(2),2,pos(3),2));
  anchor(s,'91',pos(2),2,pos(3),2);
  change(s,stamp(pos(3),1,'α'));
  anchor(s,'91',pos(2),2,pos(3),3);
  change(s,stamp(pos(2),0,'β'));
  anchor(s,'91',pos(2),3,pos(3),3);
  change(s,reply('91'));
  change(s,{kind:'word.setCommentResolved',commentId:'91',resolved:true});
  const stable=['91','92'].map(id=>item(s,id).durableId);
  assert.equal(new Set(stable).size,2);
  const first=save(s,bytes,'table-cross',current=>{
    assert.deepEqual(verifyRow(current),row);
    for(const id of ['91','92'])anchor(current,id,pos(2),3,pos(3),3);
    assert.deepEqual(['91','92'].map(id=>item(current,id).durableId),stable);
    assert.equal(detail(current,'92').replyToCommentId,'91');
    assert.equal(detail(current,'92').author,author);
    assert.equal(detail(current,'91').resolved,true);
    assert.deepEqual(map(current),old);
  });
  for(const id of ['91','92'])assert.deepEqual(shape(first.xml,id),[1,1,1]);
  rejected(first.cold,{kind:'word.deleteParagraph',paragraphId:pos(2)},/comment|anchor|table/u);
  change(first.cold,remove('91'));
  const deleted=save(first.cold,first.bytes,'table-delete',current=>{
    assert.deepEqual(verifyRow(current),row);
    assert.equal(state(current).comments.length,7);assert.deepEqual(map(current),old);
  });
  for(const id of ['91','92'])assert.deepEqual(shape(deleted.xml,id),[0,0,0]);
  for(const key of stable)assert.ok(!strFromU8(unzipSync(deleted.bytes)[ids]).includes(key));
  deleted.cold.close();
});
test('WM-24 accepts a deletion and rejects an insertion inside a range without detaching its reference',()=>{
  const bytes=tableSource(),s=open('revision.docx',bytes);
  change(s,add(pos(4),1,pos(4),9));
  const durable=item(s,'91').durableId;
  const verify=(current,count,text,right)=>{
    assert.equal(state(current).revisions.length,count);
    assert.equal(current.read({scope:'paragraph',id:pos(4)}).word.text,text);
    assert.equal(detail(current,'91').durableId,durable);
    anchor(current,'91',pos(4),1,pos(4),right);
  };
  const first=save(s,bytes,'revision-range',current=>verify(current,2,'12insold34',9));
  change(first.cold,{kind:'word.resolveRevision',resolution:'accept',revisionId:'141'});
  verify(first.cold,1,'12ins34',6);
  change(first.cold,{kind:'word.resolveRevision',resolution:'reject',revisionId:'140'});
  const final=save(first.cold,first.bytes,'revision-resolved',current=>verify(current,0,'1234',3));
  assert.deepEqual(shape(final.xml,'91'),[1,1,1]);
  final.cold.close();
});

test('MX-049 extensible records use the comment ID table, never the same-valued numbering instance',()=>{
  const extras='word/review/thread.xml',rels='word/_rels/document.xml.rels',types='[Content_Types].xml';
  const parts=unzipSync(numbered(['7D27002A','0000000A']));
  const part=(path,close,body)=>{parts[path]=strToU8(strFromU8(parts[path]).replace(close,body+close))};
  part(rels,'</Relationships>','<Relationship Id="rThread" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="review/thread.xml"/>');
  part(types,'</Types>','<Override PartName="/'+extras+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/>');
  const row=key=>'<e:commentExtensible e:durableId="'+key+'" e:dateUtc="'+date+'"/>';
  parts[extras]=strToU8('<e:commentsExtensible xmlns:e="http://schemas.microsoft.com/office/word/2018/wordml/cex">'+
    row('7D27002A')+row('7D27005A')+row('0000000A')+'</e:commentsExtensible>');
  const bytes=zipSync(parts),s=open('details.docx',bytes);
  issue(s,extras,'orphan-comment-extensible');
  assert.equal(detail(s,'42').dateUtc,date);
  assert.equal(detail(s,'90').dateUtc,date);
  assert.equal(detail(s,'43').dateUtc,undefined);
  change(s,remove('42'));
  const removed=save(s,bytes,'removed-extended',current=>{
    assert.equal(detail(current,'90').dateUtc,date);
    assert.equal(state(current).numbering.instances[0].durableId,'7D27002A');
    assert.equal(state(current).numbering.instances[1].durableId,'0000000A');
    assert.ok(!state(current).comments.some(c=>['42','43','44'].includes(c.id)));
    issue(current,extras,'orphan-comment-extensible');
  });
  const xml=strFromU8(unzipSync(removed.bytes)[extras]);
  assert.ok(!xml.includes('7D27002A'));assert.ok(xml.includes('7D27005A'));assert.ok(xml.includes('0000000A'));
  assert.ok(!removed.parts.includes(numbers));removed.cold.close();
});

test('WC-148/150 D038 text-only change, then reply to one of two roots by the same author',()=>{
  const s=open(names.D038,source);
  const before=state(s).comments.map(c=>({id:c.id,author:c.author,initials:c.initials,date:c.date,para:c.commentParagraphId,durable:c.durableId,
    text:c.text,reply:c.replyToCommentId}));
  const updated='Text only';
  change(s,{kind:'word.updateComment',commentId:'42',text:updated});
  const check=current=>{
    for(const prior of before){
      const c=item(current,prior.id);
      const {id,author,initials,date,commentParagraphId:para,durableId:durable,text,replyToCommentId:reply}=c;
      assert.deepEqual({id,author,initials,date,para,durable,text,reply},{...prior,text:id==='42'?updated:prior.text});
      assert.equal(detail(current,id).text,c.text);
    }
  };
  const edited=save(s,source,'update-text',check);
  assert.deepEqual(edited.parts,[comments]);
  const writer=item(edited.cold,'90').author;
  change(edited.cold,{...add(body,0,body,5),author:writer});
  assert.equal(detail(edited.cold,'91').author,writer);
  change(edited.cold,reply('91'));
  const logged=save(edited.cold,edited.bytes,'same-author',current=>{
    check(current);
    const actual=detail(current,'92'),parent=detail(current,'91');
    assert.equal(actual.replyToCommentId,'91');
    assert.equal(actual.date,date);assert.equal(actual.author,author);
    assert.equal(parent.author,detail(current,'90').author);
    assert.notEqual(parent.durableId,detail(current,'90').durableId);
    assert.equal(current.read({scope:'comments',id:'90'}).word.items.length,0);
    assert.deepEqual(current.read({scope:'comments',id:'91'}).word.items.map(c=>c.id),['92']);
    anchor(current,'92',body,0,body,5);
  });
  const child=item(logged.cold,'92'),owner=item(logged.cold,'91');
  const ext=strFromU8(unzipSync(logged.bytes)['word/commentsExtended.xml']);
  const entry=ext.match(/<w15:commentEx\b[^>]*>/gu).find(line=>line.includes('w15:paraId="'+child.commentParagraphId+'"'));
  assert.ok(entry.includes('w15:paraIdParent="'+owner.commentParagraphId+'"'));
  log.thread={target:owner.id,sameAuthorAs:'90',reply:child.id,date:child.date,parentParagraphId:owner.commentParagraphId,entry};
  logged.cold.close();
});
test('WC-151 D137 resolve, cold open, reopen thread and cold open while retaining author and response',()=>{
  const data=read('D137'),s=open(names.D137,data);
  const old=detail(s,'0');
  change(s,reply('0'));
  const set=resolved=>({kind:'word.setCommentResolved',commentId:'0',resolved});
  change(s,set(true));
  const verify=(current,resolved)=>{
    const c=detail(current,'0'),child=detail(current,'1');
    assert.equal(!!c.resolved,resolved);
    assert.equal(c.author,old.author);assert.equal(c.text,old.text);
    assert.equal(child.date,date);assert.equal(child.author,author);
    assert.equal(child.replyToCommentId,'0');assert.equal(child.text,'Review response');
    log.resolution??=[];log.resolution.push({id:c.id,resolved:!!c.resolved,child:child.id,date:child.date,text:child.text});
  };
  const closed=save(s,data,'resolved',current=>verify(current,true));
  rejected(closed.cold,reply('0'),/Reopen/u);
  change(closed.cold,set(false));
  const active=save(closed.cold,closed.bytes,'active',current=>verify(current,false));
  active.cold.close();
});
test('WC-147/RV-05 D067 reference-only point and multi-paragraph range have distinct XML and lifecycle',()=>{
  const data=read('D067'),s=open(names.D067,data);
  const [a,b,c]=state(s).blocks.filter(b=>b.type==='paragraph').slice(0,3).map(b=>b.id);
  change(s,add(a,3,a,3));change(s,add(b,4,c,7));
  const [point,range]=state(s).comments.map(c=>c.id);
  const both=save(s,data,'point-range',current=>{
    anchor(current,point,a,3,a,3,'point');
    anchor(current,range,b,4,c,7);
  });
  assert.deepEqual(shape(both.xml,point),[0,0,1]);assert.deepEqual(shape(both.xml,range),[1,1,1]);
  log.pointAndRange=[point,range].map(id=>({id,counts:shape(both.xml,id),anchor:span(item(both.cold,id))}));
  rejected(both.cold,{kind:'word.deleteParagraph',paragraphId:a},/comment|anchor/u);
  change(both.cold,remove(point));
  change(both.cold,{kind:'word.deleteParagraph',paragraphId:a});
  const gone=save(both.cold,both.bytes,'point-paragraph-gone',current=>{
    assert.equal(item(current,point),undefined);
    assert.ok(!state(current).blocks.some(block=>block.id===a));
    anchor(current,range,b,4,c,7);
  });
  assert.deepEqual(shape(gone.xml,point),[0,0,0]);assert.deepEqual(shape(gone.xml,range),[1,1,1]);
  gone.cold.close();
});

test('WC-146/RV-06 anonymizes an isolated D137 export while preserving the original and all review text',()=>{
  const data=read('D137'),s=open(names.D137,data),original=state(s);
  const text=w=>w.blocks.map(b=>b.text);
  const content=w=>w.comments.map(c=>[c.id,c.text,c.date,c.durableId,...span(c)]);
  const revisions=w=>w.revisions.map(c=>[c.id,c.text,c.type,c.date]);
  const before=original.people.records;
  assert.equal(before.length,2);
  assert.ok(before.some(row=>row.presence));
  rejected(s,{kind:'word.anonymizeReviewers'},/Confirm/u);
  change(s,{kind:'word.anonymizeReviewers',confirm:true});
  const copy=save(s,data,'D137-anonymous-copy',current=>{
    const changed=state(current),records=changed.people.records;
    assert.deepEqual(records.map(x=>x.author),['Reviewer 1','Reviewer 2']);
    assert.ok(records.every(x=>!x.presence));
    assert.deepEqual(text(changed),text(original));
    assert.deepEqual(content(changed),content(original));
    assert.deepEqual(revisions(changed),revisions(original));
    const authorOf=name=>records[before.findIndex(x=>x.author===name)].author;
    for(const group of ['comments','revisions']){
      for(const [i,object] of changed[group].entries())assert.equal(object.author,authorOf(original[group][i].author));
    }
    assert.equal(detail(current,'0').author,records[1].author);
  });
  const bytes=unzipSync(copy.bytes);
  assert.deepEqual(copy.parts,[main,comments,original.people.partPath].sort());
  for(const path of copy.parts){
    const value=strFromU8(bytes[path]);
    for(const row of before){
      assert.ok(!value.includes(row.author));
      if(row.presence)assert.ok(!value.includes(row.presence.userId));
    }
  }
  const fresh=open(names.D137,read('D137'));
  assert.deepEqual(state(fresh).people,original.people);
  assert.deepEqual(state(fresh).revisions.map(c=>c.author),original.revisions.map(c=>c.author));
  assert.deepEqual(state(fresh).comments.map(c=>c.author),original.comments.map(c=>c.author));
  log.anonymous={aliases:state(copy.cold).people.records.map(r=>r.author),reviewChanges:original.revisions.length,
    comments:original.comments.length,original:hash(data),after:hash(read('D137')),copy:hash(copy.bytes)};
  fresh.close();copy.cold.close();
});

test('WC-152/153/154 RV-06 persist a document-local comment task, update, then undo only the selected event',()=>{
  // Static package metadata only, with fictitious local user IDs.
  const actor={userProvider:'AD',userName:'Test editor',userId:'fixture:editor'};
  const assignee={userProvider:'AD',userName:'Test reviewer',userId:'fixture:reader'};
  const taskPart='word/tasks.xml';
  const s=open(names.D038,source),start=state(s);
  const create={kind:'word.createCommentTask',commentId:'42',title:'Local note',actor,assignees:[assignee],time:date,priority:3};
  rejected(s,{...create,commentId:'777'},/not found|does not exist/u);
  change(s,create);
  const taskId=state(s).tasks[0].id;
  const unchanged=w=>w.comments.map(({taskIds,...rest})=>rest);
  const view=(current,title,percentComplete,priority)=>{
    const w=state(current),[task]=w.tasks;
    assert.equal(w.tasks.length,1);assert.equal(task.id,taskId);
    assert.deepEqual(unchanged(w),unchanged(start));
    assert.deepEqual(w.comments.filter(c=>c.taskIds?.length).map(c=>[c.id,c.taskIds]),[['42',[taskId]]]);
    assert.equal(task.commentId,'42');assert.equal(task.commentDurableId,detail(current,'42').durableId);
    assert.deepEqual([task.title,task.percentComplete,task.priority],[title,percentComplete,priority]);
    assert.deepEqual(task.assignees,[assignee]);
    assert.deepEqual(task.createdBy,actor);assert.ok(task.history.every(e=>e.actor.userId===actor.userId));
    return task;
  };
  const first=save(s,source,'D038-local-task',current=>{
    const task=view(current,'Local note',0,3);
    assert.deepEqual(task.history.map(e=>e.type),['create','set-title','assign','priority']);
  });
  assert.ok(first.parts.includes(taskPart));
  const old=state(first.cold).tasks[0];
  const update={kind:'word.updateCommentTask',actor,taskId,title:'Reviewed',time:'2026-12-16T04:06:06Z',percentComplete:75,priority:4};
  rejected(first.cold,{...update,percentComplete:101},/100|progress|invalid/iu);
  change(first.cold,update);
  const next=save(first.cold,first.bytes,'D038-task-updated',current=>{
    const task=view(current,'Reviewed',75,4);
    assert.deepEqual(task.history.slice(0,4),old.history);
    assert.deepEqual(task.history.slice(4).map(e=>e.type),['set-title','progress','priority']);
    assert.equal(task.lastChangedAt,update.time);
  });
  assert.deepEqual(next.parts,[taskPart]);
  const previous=state(next.cold).tasks[0];
  const target=previous.history[5].id;
  const undo={kind:'word.undoCommentTaskEvent',actor,taskId,eventId:target,time:'2026-12-16T04:07:06Z'};
  rejected(next.cold,{...undo,eventId:'absent'},/not found/u);
  change(next.cold,undo);
  const last=save(next.cold,next.bytes,'D038-task-reverted',current=>{
    const task=view(current,'Reviewed',0,4);
    assert.deepEqual(task.history.slice(0,-1),previous.history.map(e=>e.id===target?{...e,undone:true}:e));
    assert.deepEqual(task.history.filter(e=>e.undone).map(e=>e.id),[target]);
    const event=task.history.at(-1);
    assert.deepEqual([event.type,event.targetEventId,event.time],['undo',target,undo.time]);
  });
  assert.deepEqual(last.parts,[taskPart]);
  const final=state(last.cold).tasks[0];
  log.task={comment:final.commentId,durableId:final.commentDurableId,actor:actor.userId,assignee:assignee.userId,
    stages:[old,previous,final].map(t=>[t.title,t.percentComplete,t.priority,t.history.length]),
    history:final.history.map(e=>({id:e.id,type:e.type,time:e.time,undone:e.undone,targetEventId:e.targetEventId}))};
  const xml=strFromU8(unzipSync(last.bytes)[taskPart]);
  assert.ok(xml.includes('<t:Undo id="'+target+'"'));
  assert.ok(xml.includes(String(parseInt(final.commentDurableId,16))));
  last.cold.close();
});

test('WM-24 compile compares native markers to the imported story and refuses new unmatched references',()=>{
  const s=open(names.D038,source),ast=s.ast(),prior=hash(s.serialize());
  const corrupt=(tag,how)=>{
    const tree=structuredClone(ast.mainPart.tree);
    let count=0;
    function visit(node){
      if(!node.children)return;
      node.children=node.children.flatMap(child=>{
        if(child.name?.localName===tag&&child.attributes.some(a=>a.name.localName==='id'&&a.value==='42')){
          count++;
          return how==='remove'?[]:[child,structuredClone(child)];
        }
        visit(child);
        return [child];
      });
    }
    visit(tree);assert.equal(count,1);
    const xmlParts=ast.xmlParts.map(part=>part===ast.mainPart?{...part,modified:true,tree}:part);
    return {...ast,xmlParts};
  };
  log.compiler=[];
  for(const [tag,how,code] of [
    ['commentReference','remove','missing-comment-reference'],
    ['commentReference','duplicate','duplicate-comment-reference'],
    ['commentRangeStart','remove','unpaired-comment'],
    ['commentRangeEnd','remove','unpaired-comment'],
  ]){
    const edited=corrupt(tag,how);
    assert.throws(()=>compileDocxArchive(edited,s.entries()),new RegExp(code,'u'));
    assert.strictEqual(s.ast(),ast);
    assert.equal(hash(s.serialize()),prior);
    log.compiler.push({tag,how,code});
  }
  s.close();
});
