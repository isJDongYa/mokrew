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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';

const checkFiles = documentCheck('docx', 'table-field-updates');
// Native DOCX table references and field editing. Values in the assertions
// are independent of the formula evaluator and the Agent dependency graph.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
const { evaluateWordFormula } = await installed('docx-shared/dist/table-formula.js');

const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx');
const output=checkFiles.output;

const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={tree:buildId(),samples:{},steps:[],saved:[],rejected:[]};
after(()=>writeFileSync(join(output,'table-field-updates.json'),JSON.stringify(report,null,2)+'\n'));
const sample='mokrew-docx-visual-placeholder-20261210-01.docx';
const documentPart='word/document.xml';
const refresh={kind:'word.refreshFields',report:true,locale:'en-US'};
const read=name=>{
  const bytes=readFileSync(join(input,name));
  report.samples[name]=hash(bytes);
  return bytes;
};
const main=s=>s.ast().word.fields.filter(f=>f.sourcePartPath===documentPart);
const table=s=>s.ast().word.blocks.find(b=>b.type==='table');
const at=(s,ref)=>table(s).rows[Number(ref.slice(1))-1].cells.find(c=>c.gridColumnIndex===ref.charCodeAt(0)-65);
const paragraph=(s,ref)=>at(s,ref).blocks[0];
const fieldAt=(s,ref)=>main(s).find(f=>f.paragraphId===paragraph(s,ref).id);
const dependency=(s,f)=>readDocxAgentView(s.ast(),{scope:'fields',id:f.id}).word.dependencies;
const insert=(p,instruction,representation='simple',result='OLD',offset=0)=>({
  kind:'word.insertField',paragraphId:p.id,offset,representation,instruction,result,
});
const set=(s,ref,value)=>{
  const p=paragraph(s,ref);
  return {kind:'word.editTextSelection',paragraphId:p.id,startOffset:0,endOffset:p.text.length,text:String(value)};
};
function edit(s,command,expected=true){
  const old=s.ast(),original=s.serialize();
  const receipt=s.apply(command),revised=s.ast();
  assert.equal(receipt.changed,expected,command.kind);
  if(expected){
    assert.ok(s.undo()&&s.ast()===old);
    assert.ok(Buffer.from(s.serialize()).equals(original));
    assert.ok(s.redo()&&s.ast()===revised);
  }else assert.equal(old,revised);
  return receipt;
}
function reject(s,label,command,pattern){
  const old=s.ast(),bytes=s.serialize();
  assert.throws(()=>s.apply(command),pattern,label);
  assert.equal(s.ast(),old);
  assert.ok(Buffer.from(s.serialize()).equals(bytes));
  report.rejected.push(label);
}
const fields=s=>main(s).map(f=>[f.instruction,f.result,f.dirty??false,f.locked??false]);
async function roundtrip(s,name,schemaBaseline){
  const expected=fields(s);
  const bytes=s.save();
  s.close();
  const file=name+'.docx';
  writeFileSync(join(output,file),bytes);
  const reopened=open(file,readFileSync(join(output,file)));
  assert.deepEqual(fields(reopened),expected,file);
  const schema=await reopened.validateSchema();
  if(schemaBaseline)assert.deepEqual(schema.issues,schemaBaseline.issues);
  else assert.equal(schema.issueCount,0,JSON.stringify(schema.issues?.slice(0,2)));
  report.saved.push({file,sha256:hash(bytes),fields:expected,issues:schema.issueCount,originalIssues:schemaBaseline?.issueCount??0});
  return reopened;
}

function grid(values,targets,representation){
  const s=open(sample,read(sample));
  edit(s,{kind:'word.insertParagraph',text:''});
  edit(s,{kind:'word.insertTable',afterParagraphId:s.ast().word.blocks.at(-1).id,rows:5,columns:5});
  edit(s,{kind:'document.batch',commands:[
    ...Object.entries(values).map(([ref,v])=>set(s,ref,v)),
    ...Object.entries(targets).map(([ref,expr])=>insert(paragraph(s,ref),'= '+expr,representation)),
  ]});
  const bytes=s.save();
  s.close();
  return open('seed.docx',bytes);
}
function merge(s,refs){
  const cellIds=refs.map(ref=>at(s,ref).id);
  return edit(s,{kind:'word.mergeTableCells',tableId:table(s).id,startCellId:cellIds[0],endCellId:cellIds.at(-1),cellIds});
}
function update(s,ref,label,expected,{change=true,reason,changedParagraphIds,dirty=true}={}){
  const f=fieldAt(s,ref),before=dependency(s,f);
  const evaluated=evaluateWordFormula(s.ast().word.blocks,f.paragraphId,f.instruction);
  assert.equal(before.dirty,dirty,label+' stale flag');
  const sources=before.sources.filter(item=>item.type==='paragraph').map(item=>item.key);
  assert.deepEqual(sources,[...evaluated.paragraphs],label+' AST dependencies');
  const receipt=edit(s,{...refresh,...(changedParagraphIds?{changedParagraphIds}:{fieldIds:[f.id]})},change);
  const result=fieldAt(s,ref);
  const diagnostic=receipt.diagnostics.find(d=>d.id===f.id);
  assert.equal(diagnostic.reason,reason??(change?'field-updated':'field-unchanged'),label);
  assert.equal(result.result,expected,label);
  assert.equal(result.instruction,f.instruction);
  assert.equal(paragraph(s,ref).text,expected,label);
  const after=dependency(s,result);
  assert.equal(after.dirty,false,label+' cleared after refresh');
  report.steps.push({label,ref,representation:f.representation,instruction:f.instruction,previous:f.result,expected,
    result:result.result,details:evaluated.details,error:evaluated.error,oldReason:before.reason,
    sources,diagnostic:diagnostic.reason,afterDirty:after.dirty});
  return {before,after,evaluated};
}

test('TB-10/FL-32 merged logical addresses, single columns and whole rows count visible cells once',async()=>{
  for(const representation of ['simple','complex']){
    let s=grid({A1:7,C1:'Heading',D1:0,C2:3,D2:-3,A3:-7,B3:0},{E5:'SUM(B1:B3)'},representation);
    const initial=update(s,'E5','one zero and two blanks','0');
    assert.deepEqual(initial.evaluated.details,{target:'E5',range:'B1:B3',numeric:1,text:0,blank:2,result:'0'});
    merge(s,['A1','B1','A2','B2']);
    assert.equal(at(s,'A1').colSpan,2);
    assert.equal(at(s,'A2').verticalMerge,'continue');
    const stale=dependency(s,fieldAt(s,'E5'));
    assert.equal(stale.reason,'formula-result-mismatch');
    assert.ok(stale.sources.some(dep=>dep.key===paragraph(s,'A1').id));
    s=await roundtrip(s,'merged-before-refresh-'+representation);
    assert.equal(fieldAt(s,'E5').result,'0');
    assert.equal(dependency(s,fieldAt(s,'E5')).dirty,true);
    const merged=update(s,'E5','B1 and B2 now share A1','7');
    assert.equal(merged.evaluated.details.numeric,2);
    assert.equal(merged.evaluated.details.blank,0);
    assert.equal(merged.before.sources.length,5); // the master has four paragraphs plus B3
    edit(s,set(s,'A1',9));
    assert.equal(dependency(s,fieldAt(s,'E5')).reason,'formula-result-mismatch');
    edit(s,{...refresh,changedParagraphIds:[paragraph(s,'D1').id]},false);
    update(s,'E5','only the merged source changed','9',{changedParagraphIds:[paragraph(s,'A1').id]});
    const expressions=[
      ['B2+1','10'],['SUM(A:A)','2'],['SUM(B:B)','9'],['SUM(1:1)','9'],['SUM(2:2)','9'],
      ['SUM(3:1)','2'],['SUM(B:A)','2'],['COUNT(A1:D3)','6'],['COUNT(A1:B2)','1'],
      ['SUM(A1:D3)','2'],['SUM(B1:B2)','9'],['AVERAGE(A1:B3)','0.666666666666667'],
      ['SUM(A4:D4)','#VALUE!'],['COUNT(A4:D4)','0'],['SUM(D1:D1)','0'],['SUM(Z1:Z5)','#REF!'],
    ];
    for(const [expression,value] of expressions){
      edit(s,{kind:'word.updateField',fieldId:fieldAt(s,'E5').id,instruction:'= '+expression,result:'OLD',dirty:true});
      const reason=value==='#REF!'?'field-formula-invalid-reference':value==='#VALUE!'?'field-formula-error':undefined;
      const r=update(s,'E5',expression,value,{reason});
      if(expression==='SUM(A1:D3)')assert.deepEqual(r.evaluated.details,{target:'E5',range:'A1:D3',numeric:6,text:1,blank:2,result:'2'});
      s=await roundtrip(s,'range-'+representation+'-'+expressions.findIndex(([expr])=>expr===expression));
      assert.equal(paragraph(s,'E5').text,value);
    }
    s.close();
  }
});

test('TB-10/FL-32 changing coordinates invalidates the issuing field without rewriting its literal address',async()=>{
  for(const representation of ['simple','complex']){
    let s=grid({A1:2,A2:4,B1:8,B2:16},{E5:'SUM(A1:B2)'},representation);
    update(s,'E5','original rectangular range','30');
    const src=paragraph(s,'A1');
    edit(s,set(s,'A1',3));
    update(s,'E5','edit only A1','31',{changedParagraphIds:[src.id]});
    const commands=[
      ['insert row',()=>({kind:'word.insertTableRow',tableId:table(s).id,referenceRowId:table(s).rows[0].id,position:'after'}),'E6','11'],
      ['fill new row',()=>set(s,'A2',3),'E6','14'],
      ['delete row',()=>({kind:'word.deleteTableRow',tableId:table(s).id,rowId:table(s).rows[1].id}),'E5','31'],
      ['insert column',()=>({kind:'word.insertTableColumn',tableId:table(s).id,referenceCellId:at(s,'A1').id,gridOffset:1}),'F5','7'],
      ['fill new column',()=>set(s,'B1',5),'F5','12'],
      ['delete column',()=>({kind:'word.deleteTableColumn',tableId:table(s).id,cellId:at(s,'B1').id}),'E5','31'],
    ];
    for(const [name,command,ref,value] of commands){
      edit(s,command());
      assert.equal(fieldAt(s,ref).instruction,'= SUM(A1:B2)');
      const {before}=update(s,ref,name,value);
      assert.equal(before.reason,'formula-result-mismatch',name);
      s=await roundtrip(s,name.replaceAll(' ','-')+'-'+representation);
      assert.equal(paragraph(s,ref).text,value);
    }
    s.close();
  }
});

test('TB-10/FL-32 directional ranges exclude the target merge, covered self references preserve caches',async()=>{
  const s=grid({E3:5,C5:7,A3:11,C1:13},{},'simple');
  merge(s,['C3','D3','C4','D4']);
  edit(s,insert(paragraph(s,'C3'),'= SUM(RIGHT)','complex'));
  for(const [direction,result] of [['RIGHT','5'],['BELOW','7'],['LEFT','11'],['ABOVE','13']]){
    if(direction!=='RIGHT')edit(s,{kind:'word.updateField',fieldId:fieldAt(s,'C3').id,instruction:'= SUM('+direction+')'});
    update(s,'C3','merged target '+direction,result);
  }
  edit(s,{kind:'word.updateField',fieldId:fieldAt(s,'C3').id,instruction:'= SUM(D4:D4)'});
  const f=fieldAt(s,'C3'),prior=dependency(s,f);
  assert.equal(prior.problem,'field-cycle');
  const receipt=edit(s,refresh,false);
  assert.equal(receipt.diagnostics[0].reason,'field-cycle');
  assert.equal(fieldAt(s,'C3').result,'13');
  report.steps.push({label:'covered cell self reference',old:'13',diagnostic:'field-cycle',result:'13'});
  const r=await roundtrip(s,'covered-self-reference');
  assert.equal(dependency(r,fieldAt(r,'C3')).problem,'field-cycle');
  r.close();
});

const ordinary=s=>s.ast().word.blocks.find(b=>b.type==='paragraph'&&b.runs.length===1&&b.text.length>15);
const current=(s,id)=>s.ast().word.blocks.find(b=>b.id===id);
const mark=(s,name)=>s.ast().word.bookmarks.find(m=>m.name===name);
const native=s=>s.readPart(documentPart).toString();
function changePart(bytes,transform,part=documentPart){
  const parts=unzipSync(bytes),source=strFromU8(parts[part]),updated=transform(source);
  assert.notEqual(source,updated,part);
  parts[part]=strToU8(updated);
  return zipSync(parts);
}
function remove(id,keepResult){
  return {kind:'word.deleteField',fieldId:id,...(keepResult===undefined?{}:{keepResult})};
}

test('WC-107 simple and complex fields share a D015 paragraph without changing adjacent text or boundary order',async()=>{
  const name='docx-08-long-document-breaks.docx',s=open(name,read(name));
  const original=await s.validateSchema();
  const p=ordinary(s);
  edit(s,insert(p,'= 1+1','simple','old',3));
  edit(s,insert(p,'= 2+3','complex','old',9));
  const check=(doc,a,b)=>{
    const fs=main(doc).filter(f=>f.paragraphId===p.id);
    assert.deepEqual(fs.map(f=>[f.ordinal,f.representation,f.result]),[[0,'simple',a],[1,'complex',b]]);
    assert.deepEqual(fs[1].boundaries.map(x=>x.kind),['begin','separate','end']);
    assert.deepEqual(current(doc,p.id).runs.map(run=>[run.text,run.fieldId]),[
      [p.text.slice(0,3),undefined],[a,fs[0].id],[p.text.slice(3,6),undefined],[b,fs[1].id],[p.text.slice(6),undefined]]);
  };
  check(s,'old','old');
  edit(s,refresh);
  check(s,'2','5');
  const r=await roundtrip(s,'adjacent-fields',original);
  check(r,'2','5');
  r.close();
});

test('WC-108 a D052 child instruction makes the parent stale, preserving old output until explicit refresh',async()=>{
  const name='docx-39-west-reach-calibration-release.docx',s=open(name,read(name));
  const original=await s.validateSchema();
  const parent=doc=>main(doc).find(f=>f.nestedFieldIds?.length);
  const child=doc=>main(doc).find(f=>f.id===parent(doc).nestedFieldIds[0]);
  const boundaries=doc=>parent(doc).boundaries.map(({kind,ordinal})=>[kind,ordinal]);
  const syntax=boundaries(s);
  assert.equal(child(s).instruction,'PAGE');
  assert.equal(parent(s).result,'Release recorded');
  assert.ok(!parent(s).dirty);
  reject(s,'nested parent',remove(parent(s).id,true),/nested/u);
  reject(s,'nested child',remove(child(s).id,true),/nested/u);
  edit(s,{kind:'word.updateField',fieldId:parent(s).id,locked:true});
  reject(s,'child of locked field',{kind:'word.updateField',fieldId:child(s).id,instruction:'= -1'},/Unlock/u);
  edit(s,{kind:'word.updateField',fieldId:parent(s).id,locked:false});
  edit(s,{kind:'word.updateField',fieldId:child(s).id,instruction:'= -1'});
  const check=doc=>{
    assert.equal(parent(doc).result,'Release recorded');
    assert.equal(parent(doc).dirty,true);
    assert.equal(dependency(doc,parent(doc)).dirty,true);
    assert.deepEqual(boundaries(doc),syntax);
    assert.equal(child(doc).instruction,'= -1');
    assert.equal(child(doc).result,'1');
  };
  check(s);
  const r=await roundtrip(s,'stale-parent',original);
  check(r);
  edit(r,{...refresh,fieldIds:[child(r).id,parent(r).id]});
  assert.equal(child(r).result,'-1');
  assert.equal(parent(r).result,'Pending');
  assert.equal(dependency(r,parent(r)).dirty,false);
  (await roundtrip(r,'updated-parent',original)).close();
});

test('WC-109 removing each field representation in D011 preserves surrounding bookmarks and optionally its original runs',async()=>{
  const name='docx-04-multilingual-formatting.docx';
  for(const representation of ['simple','complex'])for(const keep of [true,false]){
    const s=open(name,read(name)),original=await s.validateSchema(),p=ordinary(s);
    const bookmark='KeepWordRange';
    edit(s,{kind:'word.insertBookmark',name:bookmark,startParagraphId:p.id,endParagraphId:p.id,startOffset:1,endOffset:9});
    edit(s,insert(p,'= 7*6',representation,'42',3));
    const inserted=main(s).find(f=>f.paragraphId===p.id);
    assert.equal(current(s,p.id).text,p.text.slice(0,3)+'42'+p.text.slice(3));
    assert.equal(mark(s,bookmark).endOffset,11);
    edit(s,{kind:'word.updateField',fieldId:inserted.id,locked:true});
    reject(s,'locked '+representation+' '+keep,remove(inserted.id,keep),/locked/iu);
    edit(s,{kind:'word.updateField',fieldId:inserted.id,locked:false});
    reject(s,'invalid keepResult '+representation+' '+keep,remove(inserted.id,'yes'),/boolean/iu);
    edit(s,remove(inserted.id,keep?true:undefined));
    const check=doc=>{
      const para=current(doc,p.id),m=mark(doc,bookmark);
      assert.equal(main(doc).some(f=>f.paragraphId===p.id),false);
      assert.ok(para.runs.every(run=>!run.fieldId));
      assert.equal(para.text,p.text.slice(0,3)+(keep?'42':'')+p.text.slice(3));
      assert.deepEqual([m.startParagraphId,m.startOffset,m.endParagraphId,m.endOffset],[p.id,1,p.id,keep?11:9]);
    };
    check(s);
    const r=await roundtrip(s,'delete-'+representation+'-'+(keep?'keep':'whole'),original);
    check(r);
    r.close();
  }
});

test('WC-109 shared complex runs and multi-style results keep their native formatting, revisions are protected',async()=>{
  const field=type=>'<w:fldChar w:fldCharType="'+type+'"/>';
  const source='<w:p><w:r><w:t>Left</w:t>'+field('begin')+'<w:instrText> QUOTE "abc" </w:instrText>'+field('separate')+
    '<w:t>a</w:t></w:r><w:r><w:rPr><w:b/><w:color w:val="963551"/></w:rPr><w:t>b</w:t></w:r>'+
    '<w:r><w:rPr><w:i/></w:rPr><w:t>c</w:t>'+field('end')+'<w:t>Right</w:t></w:r></w:p>';
  const base=changePart(read(sample),v=>v.replace('<w:body>','<w:body>'+source));
  for(const keep of [true,false]){
    const s=open(sample,base);
    assert.equal(main(s)[0].result,'abc');
    edit(s,remove(main(s)[0].id,keep));
    const r=await roundtrip(s,keep?'same-run-keep':'same-run-whole');
    const para=r.ast().word.blocks[0];
    assert.equal(para.text,keep?'LeftabcRight':'LeftRight');
    if(keep){
      const mid=para.runs.find(run=>run.text==='b');
      assert.ok(mid.bold);
      assert.equal(mid.color,'#963551');
      assert.equal(para.runs.find(run=>run.text.includes('c')).italic,true);
    }
    assert.equal(para.runs.at(-1).italic,true);
    assert.doesNotMatch(native(r),/w:(?:fldChar|instrText)/u);
    r.close();
  }
  const revision=changePart(base,v=>v.replace('<w:r><w:rPr><w:b/>','<w:ins w:id="54" w:author="Review"><w:r><w:rPr><w:b/>')
    .replace('<w:t>b</w:t></w:r>','$&</w:ins>'));
  const s=open(sample,revision);
  reject(s,'existing revision wrapper',remove(main(s)[0].id,true),/revised|revision|wrapped/iu);
  s.close();
  const active=changePart(read('docx-39-west-reach-calibration-release.docx'),v=>v.replace('</w:settings>','<w:trackRevisions/></w:settings>'),'word/settings.xml');
  const tracked=open('tracked.docx',active);
  assert.equal(tracked.ast().word.trackChanges,true);
  reject(tracked,'tracking active',remove(main(tracked)[0].id,true),/tracked|tracking|修订/iu);
  tracked.close();
});

test('WC-110 D072 distinguishes expired, locked and missing source values',async()=>{
  const name='docx-47-bibliography-register.docx',s=open(name,read(name));
  const original=await s.validateSchema();
  const stale=main(s).find(f=>f.instruction.startsWith('CITATION Chen19')&&f.instruction.includes('Board24'));
  const locked=main(s).find(f=>f.locked),offline=main(s).find(f=>f.instruction.includes('Missing01'));
  edit(s,{kind:'word.updateField',fieldId:stale.id,result:'OLD',dirty:true});
  const ids=[stale.id,locked.id,offline.id];
  const receipt=edit(s,{...refresh,fieldIds:ids});
  const reasons=ids.map(id=>receipt.diagnostics.find(d=>d.id===id).reason);
  assert.deepEqual(reasons,['field-updated','field-locked','field-bibliography-source-missing']);
  const missing=dependency(s,offline);
  assert.equal(missing.problem,reasons[2]);
  assert.deepEqual(missing.sources,[{type:'bibliography',key:'Missing01'}]);
  report.steps.push({label:'D072 stale, locked and offline',reasons});
  const r=await roundtrip(s,'field-contexts',original);
  assert.deepEqual(ids.map(id=>main(r).find(f=>f.id===id).result),[stale.result,locked.result,offline.result]);
  assert.equal(main(r).find(f=>f.id===locked.id).locked,true);
  r.close();
});

test('FL-32 downstream consumers cannot present an obsolete formula cache as current',async()=>{
  const s=grid({A1:9,B1:10},{D5:'A1+B1',E5:'D5*2'},'complex');
  edit(s,refresh);
  const pair=doc=>['D5','E5'].map(ref=>fieldAt(doc,ref).result);
  assert.deepEqual(pair(s),['19','38']);
  const source=paragraph(s,'B1').id;
  edit(s,set(s,'B1',-8));
  assert.deepEqual(pair(s),['19','38']);
  const before=['D5','E5'].map(ref=>dependency(s,fieldAt(s,ref)));
  assert.deepEqual(before.map(d=>d.reason),['formula-result-mismatch','upstream-field-dirty']);
  assert.ok(before.every(d=>d.dirty));
  edit(s,{...refresh,changedParagraphIds:[source]});
  assert.deepEqual(pair(s),['1','2']);
  const r=await roundtrip(s,'transitive-refresh');
  assert.deepEqual(pair(r),['1','2']);
  assert.ok(['D5','E5'].every(ref=>!dependency(r,fieldAt(r,ref)).dirty));
  report.steps.push({label:'two-cell dependent chain',before:before.map(d=>d.reason),old:['19','38'],result:pair(r)});
  r.close();

  const x=grid({A5:4},{D1:'E1*2',E1:'A5+1'},'simple');
  edit(x,refresh);
  const currentPair=doc=>['E1','D1'].map(ref=>fieldAt(doc,ref).result);
  assert.deepEqual(currentPair(x),['5','10']);
  const unused=paragraph(x,'A5').id;
  edit(x,{kind:'word.deleteTableRow',tableId:table(x).id,rowId:table(x).rows[4].id});
  reject(x,'deleted source selection',{...refresh,changedParagraphIds:[unused]},/current source paragraphs/iu);
  for(const ref of ['E1','D1'])assert.ok(dependency(x,fieldAt(x,ref)).dirty);
  const receipt=edit(x,refresh);
  assert.deepEqual(receipt.diagnostics.map(d=>d.reason),['field-formula-invalid-reference','field-formula-invalid-reference']);
  assert.deepEqual(currentPair(x),['#REF!','#REF!']);
  const saved=await roundtrip(x,'removed-reference');
  assert.deepEqual(currentPair(saved),['#REF!','#REF!']);
  report.steps.push({label:'referenced row deleted',previous:['5','10'],diagnostics:receipt.diagnostics.map(d=>d.reason),result:currentPair(saved)});
  saved.close();
});

test('FL-32 invalid continuation and omitted coordinates are missing references, never aliases for another cell',()=>{
  const cell=(id,position,value,format={})=>({blocks:[{id,text:value}],gridColumnIndex:position,...format});
  const check=(first,second,expression,expected)=>{
    const table={type:'table',rows:[first,second,{cells:[cell('a',0,'1'),cell('b',1,'2'),cell('target',2,'OLD')]}]};
    const calculated=evaluateWordFormula([table],'target','= '+expression);
    assert.equal(calculated.error??calculated.details?.result,expected);
    report.steps.push({label:'grid validity',expression,expected,error:calculated.error,result:calculated.details?.result});
  };
  const first={cells:[cell('a1',0,'7',{verticalMerge:'restart',colSpan:2}),cell('c1',2,'9')]};
  const second={cells:[cell('a2',0,'',{verticalMerge:'continue',colSpan:2}),cell('c2',2,'2')]};
  check(first,second,'SUM(B2:C2)','9');
  check(first,{cells:[cell('a2',0,'',{verticalMerge:'continue'}),cell('b2',1,'42'),cell('c2',2,'2')]},'B2','#REF!');
  check({...first,cells:[cell('a1',0,'7',{colSpan:2}),cell('c1',2,'9')]},second,'B2','#REF!');
  const gap={gridBefore:1,cells:[cell('b2',1,'11'),cell('c2',2,'2')]};
  check(first,gap,'A2','#REF!');
  check(first,gap,'B2','11');
});
