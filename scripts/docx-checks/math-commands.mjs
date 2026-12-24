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
const checkFiles = documentCheck('docx', 'math-commands');
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const sha=data=>createHash('sha256').update(data).digest('hex');
const report={build:buildId(),sources:{},commands:[],protected:[]};
const record=()=>writeFileSync(join(out,'math-commands.json'),JSON.stringify(report,null,2)+'\n');
const source={};
for(const [id,name,prefix] of [
  ['D046','docx-33-reservoir-flow-equations.docx','eec74a4c46b3'],
  ['D047','docx-34-intake-calibration-worksheet.docx','1ec461eccb7f'],
]){
  const bytes=readFileSync(join(root,name));
  const hash=sha(bytes);
  assert.ok(hash.startsWith(prefix),name);
  writeFileSync(join(out,name),bytes);
  source[id]=readFileSync(join(out,name));
  report.sources[id]={name,hash};
}
const document='word/document.xml';
const zip=parts=>Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1),level:1}));
const xml=(bytes,key=document)=>strFromU8(unzipSync(bytes)[key]);
const eqs=s=>s.read({scope:'equations',limit:100}).word.items;
const item=(s,id)=>s.read({scope:'equations',id}).word.item;
const tree=node=>[node.name??node.text,...(node.children??[]).map(tree)];
const issues=async(s,part)=>(await s.validateSchema(undefined,part)).issues.map(({xpath,detail})=>({xpath,detail}));

const adjust=(id,mutate)=>{
  const parts=unzipSync(source[id]),old=strFromU8(parts[document]),changed=mutate(old);
  assert.notEqual(changed,old);
  parts[document]=strToU8(changed);
  return zip(parts);
};
const deny=(s,id,command,reason)=>{
  const before=s.ast(),state=s.state(),hash=sha(s.save());
  let error;
  assert.throws(()=>s.apply(command),e=>{error=e.message;return !reason||reason.test(e.message)});
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.equal(sha(s.save()),hash);
  report.protected.push({id,command,error,unchanged:hash});
};
const address=target=>({paragraphId:target.paragraphId,ordinal:target.ordinal});
const slot=(target,path,expected,text)=>({kind:'word.editMathSlot',...address(target),path,expected,text});
const describe=target=>({text:target.text,tree:tree(target.ast),range:[target.startOffset,target.endOffset],
  display:target.display,linear:target.linear,commands:target.operations});
const find=(s,id)=>item(s,eqs(s).find(row=>row.paragraphId===id).id);
const at=(root,path)=>path.reduce((current,index)=>current.children.filter(a=>a.kind==='element')[index],root);
const value=(root,path)=>at(root,path).children.map(a=>a.text).join('');
const p=i=>'word:para:'+i;
const trial=async(id,key,label,bytes,prepare)=>{
  const name=report.sources[key].name,s=open(name,bytes),initial=xml(bytes),before=s.ast();
  const schema=await issues(s,document);
  const {command,verify}=prepare(s);
  const receipt=s.apply(command);
  assert.ok(receipt.changed);
  assert.deepEqual(receipt.changedParts,[document]);
  const updated=s.ast(),checks=verify(s);
  assert.ok(s.undo()&&s.ast()===before);
  assert.equal(sha(s.save()),sha(bytes));
  assert.ok(s.redo()&&s.ast()===updated);
  assert.deepEqual(verify(s),checks);
  const saved=Buffer.from(s.save());
  const output=join(out,label+'.docx');
  writeFileSync(output,saved);
  const cold=open(name,readFileSync(output));
  assert.deepEqual(await issues(cold,document),schema);
  assert.deepEqual(verify(cold),checks);
  assert.notEqual(xml(saved),initial);
  cold.close();
  s.close();
  report.commands.push({id,key,label,initial:sha(bytes),saved:sha(saved),command,parts:receipt.changedParts,
    undoExact:true,redo:true,reopened:true,unchangedDiagnostics:schema,checks});
  record();
  return saved;
};
// Apply the same operations exposed by the equation toolbar. The agent view
// and the renderer must agree after an undo, a redo and a new disk session.
const {wordFormulaFont}=await installed('document/dist/ui/office-math.js');
const sourceParagraph=p(33000007), destination=p(33000008);
const font='Cambria Math';
const equationCase=(label,bytes,prepare)=>trial('D046','D046',label,bytes,prepare);
const numbered=(s,id)=>{
  const fields=s.ast().word.fields.filter(f=>f.instruction.includes('SEQ MokrewEquation'));
  assert.deepEqual(fields.map(f=>f.paragraphId),id?[id]:[]);
  if(id)assert.equal(fields[0].result,'\u202f(1)');
};
const styled=await equationCase('equation-font',source.D046,s=>{
  const original=find(s,sourceParagraph);
  const command={kind:'word.setMathFont',...address(original),font};
  deny(s,'D046',{...command,font:' '},/font/u);
  return {command,verify:session=>{
    const changed=find(session,sourceParagraph);
    assert.equal(wordFormulaFont(changed),font);
    assert.equal(changed.linear,original.linear);
    assert.equal(changed.text,original.text);
    return {font,linear:changed.linear};
  }};
});
const numberedData=await equationCase('equation-number',styled,s=>{
  const command={kind:'word.toggleMathNumber',...address(find(s,sourceParagraph))};
  deny(s,'D046',{...command,ordinal:999});
  return {command,verify:session=>{
    numbered(session,sourceParagraph);
    return describe(find(session,sourceParagraph));
  }};
});
const moved=await equationCase('equation-move',numberedData,s=>{
  const original=find(s,sourceParagraph);
  const command={kind:'word.moveMath',...address(original),destination,offset:0};
  const count=eqs(s).length;
  deny(s,'D046',{...command,offset:-1});
  return {command,verify:session=>{
    assert.equal(eqs(session).length,count);
    assert.ok(!eqs(session).some(row=>row.paragraphId===sourceParagraph));
    const target=find(session,destination);
    assert.equal(target.startOffset,0);
    assert.equal(target.linear,original.linear);
    assert.equal(wordFormulaFont(target),font);
    numbered(session,destination);
    return describe(target);
  }};
});
await equationCase('equation-unnumber',moved,s=>({
  command:{kind:'word.toggleMathNumber',...address(find(s,destination))},
  verify:session=>{
    numbered(session);
    const target=find(session,destination);
    assert.equal(wordFormulaFont(target),font);
    return describe(target);
  },
}));

const insert=(s,id,expression)=>{
  const paragraph=s.ast().word.blocks.find(a=>a.id===id);
  return {kind:'word.insertMath',paragraphId:id,offset:paragraph.text.length,expression};
};
await trial('UI-I110','D046','unicode-input',source.D046,s=>{
  const id=p(33000008);
  const write=text=>insert(s,id,{kind:'unicodeMath',text});
  for(const value of ['','(x+y','x/(']) deny(s,'UI-I110',write(value));
  return {command:write('x^2+y^2'),verify(now){
    const target=find(now,id);
    assert.equal(target.ast.children.filter(node=>node.name==='sSup').length,2);
    assert.equal(target.text,'x2+y2');
    assert.equal(eqs(now).length,8);
    return describe(target);
  }};
});
const nested={kind:'fraction',numerator:{kind:'radical',degree:'3',radicand:'甲'},denominator:'乙'};
const nestedData=await trial('WC-094','D046','nested',source.D046,s=>{
  const id=p(33000008);
  deny(s,'WC-094',insert(s,id,{...nested,numerator:{kind:'unknown'}}),/Unsupported/u);
  let deep=nested;
  for(let i=0;i<35;i++)deep={kind:'radical',radicand:deep};
  deny(s,'WC-094',insert(s,id,deep),/nesting/u);
  return {command:insert(s,id,nested),verify(now){
    const target=find(now,id);
    assert.equal(value(target.ast,[0,0,0,1,0,0]),'甲');
    assert.equal(value(target.ast,[0,1,0,0]),'乙');
    assert.equal(at(target.ast,[0,0,0]).name,'rad');
    assert.equal(at(target.ast,[0,1]).name,'den');
    assert.equal(eqs(now).length,8);
    return describe(target);
  }};
});
for(const [part,path,text,replacement] of [['num',[0,0,0,1,0,0],'甲','水'],['den',[0,1,0,0],'乙','流']]){
  await trial('WC-094','D046','nested-'+part,nestedData,s=>{
    const target=find(s,p(33000008));
    return {command:slot(target,path,text,replacement),verify(now){
      const actual=find(now,target.paragraphId);
      assert.equal(value(actual.ast,path),replacement);
      assert.equal(actual.text,part==='num'?'3水乙':'3甲流');
      return describe(actual);
    }};
  });
}
await trial('DR-07','D046','vector-template',source.D046,s=>{
  const id=p(33000008);
  deny(s,'DR-07',insert(s,id,{kind:'accent',accent:'invalid',base:'x'}),/accent/u);
  return {command:insert(s,id,{kind:'accent',accent:'arrow',base:'x'}),verify(now){
    const actual=find(now,id);
    assert.equal(at(actual.ast,[0,0,0]).attributes[0].value,'⃗');
    assert.equal(actual.text,'x');
    return describe(actual);
  }};
});
const wrap=root=>'<m:oMath>'+root+'</m:oMath>';
const marker='<w:r><w:rPr><w:b/></w:rPr><w:t>右界</w:t></w:r>';
const radical=xml(source.D047).match(/<m:rad>.*?<\/m:rad>/u)[0];
for(const display of ['inline','block']){
  const block=display==='block';
  const contents=block?'<m:oMathPara><m:oMathParaPr><m:jc m:val="right"/></m:oMathParaPr>'+wrap(radical)+'</m:oMathPara>':wrap(radical);
  const bytes=adjust('D047',doc=>doc.replace(/<m:oMath>.*?<\/m:oMath>/u,contents+marker));
  await trial('WC-095','D047','replace-'+display,bytes,s=>{
    const id=p(34000001),target=find(s,id),original=s.ast().word.blocks.find(b=>b.id===id).text;
    assert.equal(target.display,display);
    const prefix=original.slice(0,target.startOffset);
    const left=target.startOffset;
    return {command:{kind:'word.updateMath',mathId:target.id,expression:{kind:'subscript',base:'x',subscript:'入'}},verify(now){
      const after=find(now,id);
      assert.equal(after.display,display);
      assert.equal(after.startOffset,left);
      assert.equal(after.endOffset,left+2);
      assert.equal(after.text,'x入');
      assert.equal(at(after.ast,block?[1,0]:[0]).name,'sSub');
      if(block)assert.equal(at(after.ast,[0,0]).attributes[0].value,'right');
      const text=now.ast().word.blocks.find(b=>b.id===id).text;
      assert.equal(text,prefix+'x入右界');
      assert.ok(xml(now.save()).includes(marker));
      return {original,text,...describe(after)};
    }};
  });
}
const controls='<m:argPr><m:argSz m:val="1"/></m:argPr><m:ctrlPr><w:rPr><w:sz w:val="28"/></w:rPr></m:ctrlPr>';
const matrix=adjust('D046',doc=>doc.replace('<m:e><m:r><m:t>2</m:t></m:r></m:e>','<m:e>'+controls+'</m:e>'));
for(const [label,path,expected,replacement,after] of [
  ['replace-cell',[0,1,0,2,0,0,0],'3','新',['a','','新','d']],
  ['fill-cell',[0,1,0,1,1],'','补',['a','补','3','d']],
]){
  await trial('WC-097','D046',label,matrix,s=>{
    const target=find(s,p(33000004));
    deny(s,'WC-097',slot(target,path,'stale','other'),/changed|empty/u);
    return {command:slot(target,path,expected,replacement),verify(now){
      const actual=find(now,target.paragraphId),m=at(actual.ast,[0,1,0]);
      const cells=m.children.slice(1).flatMap(row=>row.children.map(cell=>
        cell.children.find(a=>a.name==='r')?.children[0].children[0].text??''));
      assert.deepEqual(cells,after);
      assert.deepEqual(at(m,[1,1]).children.map(child=>child.name),label==='fill-cell'?['argPr','r','ctrlPr']:['argPr','ctrlPr']);
      assert.deepEqual(at(m,[1,1]).children.at(-1),at(target.ast,[0,1,0,1,1]).children.at(-1));
      return {cells,...describe(actual)};
    }};
  });
}
await trial('WC-098','D047','linear',source.D047,s=>{
  const target=find(s,p(34000001)),witness=find(s,p(34000002)),expected=target.linear;
  const op=text=>({kind:'word.writeMathLinear',...address(target),expected,text});
  assert.ok(expected.includes('H+1'));
  deny(s,'WC-098',op('x/('));
  const text=expected.replace('H+1','H+4');
  return {command:op(text),verify(now){
    const after=find(now,target.paragraphId);
    assert.equal(after.linear,text);
    assert.equal(after.text,'vin2+a3H+4');
    assert.deepEqual(describe(find(now,witness.paragraphId)),describe(witness));
    assert.equal(at(after.ast,[0,2,0]).name,'rad');
    return describe(after);
  }};
});

// A revision on operator formatting survives a local slot edit. An explicit
// review operation is required before replacing the mathematical object.
const push='<w:ins w:id="51" w:author="Observer 51" w:date="2026-12-16T05:00:00Z">';
const pop='<w:del w:id="52" w:author="Observer 52" w:date="2026-12-16T05:30:00Z">';
const props='<w:rPr><w:i/><w:sz w:val="24"/></w:rPr>';
const deletion=pop+props+'</w:del>';
const revised=push+deletion+'</w:ins>';
const ctrl=value=>'<m:ctrlPr>'+value+'</m:ctrlPr>';
const marked=adjust('D047',doc=>doc.replace('</m:fPr>',ctrl(revised)+'</m:fPr>'));
const reviewer=(s,original)=>{
  const entry=s.ast().word.revisions.map(a=>[a.id,a.type,a.author,a.date]);
  const expected=[['51','insert','Observer 51','2026-12-16T05:00:00Z'],['52','delete','Observer 52','2026-12-16T05:30:00Z']];
  assert.deepEqual(entry,expected.filter(row=>original.includes(row[0])));
  return entry;
};
const held=await trial('DR-07','D047','protected-control',marked,s=>{
  const first=find(s,p(34000001));
  reviewer(s,['51','52']);
  assert.ok(!first.operations.includes('word.writeMathLinear'));
  assert.equal(first.linear,undefined);
  for(const command of [
    {kind:'word.deleteMath',mathId:first.id},
    {kind:'word.updateMath',mathId:first.id,expression:nested},
    {kind:'word.writeMathLinear',...address(first),expected:'x',text:'x+1'},
  ])deny(s,'DR-07',command,/revision/u);
  const path=[0,1,0,0,0,0];
  return {command:slot(first,path,'v','V'),verify(now){
    const current=find(now,p(34000001));
    assert.equal(value(current.ast,path),'V');
    assert.ok(xml(now.save()).includes(ctrl(revised)));
    return {revisions:reviewer(now,['51','52']),...describe(current)};
  }};
});
for(const [change,resolution,remaining,content] of [
  ['51','accept',['52'],deletion],
  ['51','reject',[],''],
  ['52','accept',['51'],push+'</w:ins>'],
  ['52','reject',['51'],push+props+'</w:ins>'],
]){
  await trial('DR-07','D047','control-'+change+'-'+resolution,held,s=>{
    return {command:{kind:'word.resolveRevision',revisionId:change,resolution},verify(now){
      const current=find(now,p(34000001)),actual=xml(now.save()).replace(/<(m:ctrlPr|w:ins)([^>]*?)\/>/gu,'<$1$2></$1>');
      assert.ok(actual.includes(ctrl(content)),actual.match(/<m:ctrlPr>.*?<\/m:ctrlPr>/u)?.[0]);
      assert.equal(current.text,'Vin2+a3H+1');
      return {revisions:reviewer(now,remaining),control:ctrl(content),...describe(current)};
    }};
  });
}
const outer=adjust('D047',doc=>doc.replace(/<m:oMath>.*?<\/m:oMath>/u,push+'$&</w:ins>'));
const enclosed=open('outer.docx',outer);
const entry=find(enclosed,p(34000001));
for(const command of [
  {kind:'word.deleteMath',mathId:entry.id},
  {kind:'word.updateMath',mathId:entry.id,expression:nested},
  slot(entry,[0,1,0,0,0,0],'v','V'),
])deny(enclosed,'DR-07',command,/revision/u);
const many=adjust('D047',doc=>doc.replace(/<m:oMath>.*?<\/m:oMath>/u,'<m:oMathPara>$&$&</m:oMathPara>'));
const group=open('group.docx',many);
deny(group,'DR-07',{kind:'word.updateMath',mathId:find(group,p(34000001)).id,expression:nested},/multi-equation/u);
for(const {name,hash} of Object.values(report.sources))assert.equal(sha(readFileSync(join(root,name))),hash);
report.finishBuild=buildId();
record();
console.log(report.commands.length,'commands',report.protected.length,'rejected edits');
