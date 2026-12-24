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
import { editableOrderSample } from '../docx-control-design-cases.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {boundaryName,boundaryForm,boundaryLevels} from '../docx-control-boundary-sample.mjs';

const checkFiles = documentCheck('docx', 'control-boundaries');
// RV-10. Use the normal document commands on isolated copies. Protection
// remains in place on forms and on the read-only copies after it is enabled.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx'),out=checkFiles.output;
const main='word/document.xml',settings='word/settings.xml';
function artifact(name,data){

  writeFileSync(join(out,name),name.endsWith('.json')?JSON.stringify(data,null,2)+'\n':data);
}
function nested(){
  const parts=unzipSync(readFileSync(join(input,boundaryName)));
  parts[main]=strToU8(boundaryForm(strFromU8(parts[main])));
  return zipSync(parts);
}
const state=s=>s.ast().word;
const list=s=>s.read({scope:'controls',limit:100}).word.items;
const tag=(s,name)=>list(s).find(c=>c.tag===name);
function checkOwners(session,owner){
  const tables=state(session).blocks.filter(b=>b.type==='table'&&b.parentContentControlId===owner.id);
  assert.equal(tables.length,1,owner.tag);
  const members=list(session).filter(c=>c.parentContentControlId===owner.id);
  assert.deepEqual(members.map(c=>c.level),boundaryLevels);
  const [inline,block,row,cell]=members;
  const paragraph=state(session).blocks.find(b=>b.id===inline.paragraphId);
  assert.equal(paragraph.parentContentControlId,owner.id);
  assert.ok(paragraph.runs.some(r=>r.contentControl?.id===inline.id));
  const body=state(session).blocks.find(b=>b.parentContentControlId===block.id);
  assert.equal(body.text,block.text);
  const table=session.read({scope:'table',id:tables[0].id}).word;
  assert.equal(table.table.parentContentControlId,owner.id);
  assert.equal(table.items[0].id,row.rowId);
  assert.equal(table.items[1].cells[0].id,cell.cellId);
  assert.deepEqual(table.items.map(r=>r.parentContentControlId),[row.id,owner.id]);
  const parents=table.items.map(r=>r.cells.map(c=>c.parentContentControlId));
  assert.deepEqual(parents,[[row.id,row.id],[cell.id,owner.id]]);
  const cells=[];
  for(const item of table.items)for(const child of item.cells){
    const direct=session.read({scope:'cell',id:child.id}).word;
    assert.equal(direct.parentContentControlId,child.parentContentControlId);
    assert.ok(direct.items.length>0);
    assert.ok(direct.items.every(p=>p.parentContentControlId===child.parentContentControlId));
    cells.push({id:child.id,owner:direct.parentContentControlId,paragraphs:direct.items.length});
    assert.equal(child.firstBlock.parentContentControlId,child.parentContentControlId);
  }
  return {table:table.table,parents,cells};
}
const change=(s,command)=>{
  const before=s.ast(),receipt=s.apply(command),edited=s.ast();
  assert.equal(receipt.changed,true);
  assert.equal(s.undo(),true);assert.strictEqual(s.ast(),before);
  assert.equal(s.redo(),true);assert.strictEqual(s.ast(),edited);
};
const schema=async s=>(await s.validateSchema()).issues.map(issue=>[issue.part,issue.xpath]);
async function save(s,source,file,verify,issues){
  verify(s);
  const bytes=s.save();s.close();
  artifact(file+'.docx',bytes);
  const reopened=open(file+'.docx',readFileSync(join(out,file+'.docx')));
  verify(reopened);
  assert.deepEqual(await schema(reopened),issues);
  const before=unzipSync(source),after=unzipSync(bytes);
  const changed=Object.keys({...before,...after}).filter(k=>!before[k]||!after[k]||!Buffer.from(before[k]).equals(Buffer.from(after[k])));
  const result={file,changed,issues,controls:list(reopened).map(c=>({id:c.id,parent:c.parentContentControlId,level:c.level,tag:c.tag,text:c.text})),
    ranges:state(reopened).editableRanges,mode:state(reopened).settings?.documentProtection?.edit,
    enforced:state(reopened).settings?.documentProtection?.enforcement};
  reopened.close();
  return {result,after,bytes};
}

test('RV-10 removes an ordinary nested item with all four levels, preserving its sibling',async()=>{
  const report=[];
  for(const index of [0,1]){
    const source=nested(),s=open(boundaryName,source);
    const initial=list(s),issues=await schema(s);
    const target=tag(s,index?'WestEntry':'EastEntry'),keep=tag(s,index?'EastEntry':'WestEntry');
    const children=initial.filter(c=>c.parentContentControlId===target.id);
    assert.deepEqual(children.map(c=>c.level),boundaryLevels);
    assert.equal(initial.length,11);
    const before=[checkOwners(s,target),checkOwners(s,keep)];
    const removed=[target,...children].map(c=>c.id);
    change(s,{kind:'word.deleteRepeatingSectionItem',contentControlId:tag(s,'Entries').id,itemIndex:index});
    const verify=current=>{
      const items=list(current);
      assert.deepEqual(items.map(c=>c.id),initial.filter(c=>!removed.includes(c.id)).map(c=>c.id));
      assert.deepEqual(items.filter(c=>c.parentContentControlId===keep.id).map(c=>c.level),boundaryLevels);
      for(const item of items.filter(c=>c.id!==items[0].id))assert.equal(item.text,initial.find(c=>c.id===item.id).text);
      assert.equal(items[0].text,keep.text);
      checkOwners(current,keep);
      assert.deepEqual(state(current).blocks.filter(b=>!b.parentContentControlId).map(b=>b.text),['Case report','End report']);
    };
    const saved=await save(s,source,'nested-'+index,verify,issues);
    const {result,after}=saved;
    const fresh=open('saved.docx',saved.bytes);
    result.survivor=checkOwners(fresh,keep);
    fresh.close();
    assert.deepEqual(result.changed,[main]);
    const xml=strFromU8(after[main]);
    assert.equal(xml.match(/<w:sdtEndPr>/gu).length,6);
    assert.equal(xml.match(/<w:sdtContent>/gu).length,6);
    for(const id of removed)assert.ok(!xml.includes('w:id w:val="'+id.split(':').at(-1)+'"'));
    assert.ok(!xml.includes(index?'West':'East'));
    report.push({...result,before,removed});
  }
  artifact('nested.json',report);
});

test('RV-10 saves read-only controls with and without a normal editable paragraph interval',async()=>{
  const report=[];
  for(const allow of [false,true]){
    const source=nested(),s=open(boundaryName,source);
    const initial=list(s),issues=await schema(s);
    const p=state(s).blocks[0],paragraphId=p.id;
    const point=offset=>({paragraphId,offset});
    if(allow)change(s,{kind:'word.setEditableRange',range:{start:point(5),end:point(11)}});
    change(s,{kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}});
    if(allow){
      const insert=(offset,text)=>({kind:'word.editTextSelection',paragraphId,startOffset:offset,endOffset:offset,text});
      change(s,insert(5,'甲'));
      change(s,insert(12,'乙'));
    }
    const verify=current=>{
      assert.deepEqual(list(current),initial);
      const word=state(current);
      assert.equal(word.settings.documentProtection.edit,'readOnly');
      assert.equal(word.settings.documentProtection.enforcement,true);
      const ranges=word.editableRanges??[];
      assert.equal(ranges.length,Number(allow));
      if(allow)assert.deepEqual([ranges[0].start,ranges[0].end],[point(5),point(13)]);
      assert.equal(current.read({scope:'paragraph',id:paragraphId}).word.text,allow?'Case 甲report乙':'Case report');
    };
    const {result,after}=await save(s,source,'readonly-'+allow,verify,issues);
    assert.deepEqual(result.changed.sort(),(allow?[main,settings]:[settings]).sort());
    assert.match(strFromU8(after[settings]),/<w:documentProtection\b[^>]*w:edit="readOnly"/u);
    const xml=strFromU8(after[main]);
    for(const name of ['permStart','permEnd'])assert.equal(xml.split('<w:'+name+' ').length-1,Number(allow));
    report.push(result);
  }
  artifact('readonly.json',report);
});

test('RV-10 fills the two ordinary D118 fields and leaves the static review and form mode intact',async()=>{
  const name='docx-76-protected-inspection-form.docx',source=readFileSync(join(input,name));
  const s=open(name,source),issues=await schema(s);
  const field=(session,id)=>state(session).contentControls.find(c=>c.id===id);
  const operator=field(s,'76201'),box=field(s,'76202'),fixed=field(s,'76203');
  assert.equal(state(s).settings.documentProtection.edit,'forms');
  assert.equal(state(s).settings.documentProtection.enforcement,true);
  assert.equal(operator.lock,undefined);assert.equal(box.lock,undefined);assert.equal(fixed.lock,'content');
  change(s,{kind:'word.updateContentControl',contentControlId:operator.contentControlId,value:'值班记录'});
  change(s,{kind:'word.updateContentControl',contentControlId:box.contentControlId,checked:true});
  const verify=current=>{
    assert.equal(field(current,'76201').text,'值班记录');
    assert.equal(field(current,'76202').checked,true);
    assert.equal(field(current,'76203').text,fixed.text);
    assert.equal(field(current,'76203').lock,fixed.lock);
    assert.equal(state(current).settings.documentProtection.edit,'forms');
    assert.equal(state(current).settings.documentProtection.enforcement,true);
    assert.equal(current.read({scope:'controls',id:operator.contentControlId}).word.control.text,'值班记录');
  };
  const {result,after}=await save(s,source,'d118-fill',verify,issues);
  assert.deepEqual(after[settings],unzipSync(source)[settings]);
  assert.deepEqual(result.changed.sort(),['customXml/item76.xml',main]);
  assert.match(strFromU8(after['customXml/item76.xml']),/值班记录/u);
  artifact('fillable.json',result);
});

const lookup=(s,id)=>state(s).contentControls.find(c=>c.id===id);
const detailed=(s,id)=>s.read({scope:'controls',id:lookup(s,id).contentControlId}).word.control;
const shift='docx-43-east-canal-shift-register.docx';
function variant(name,modify){
  const parts=unzipSync(readFileSync(join(input,name)));
  const previous=strFromU8(parts[main]),xml=modify(previous);
  assert.notEqual(previous,xml);
  return zipSync({...parts,[main]:strToU8(xml)});
}
function reject(s,command,expected){
  const prior=s.ast(),usage=s.historyUsage(),bytes=s.serialize();
  let message;
  assert.throws(()=>s.apply(command),error=>{message=error.message;return expected.test(message)});
  assert.strictEqual(s.ast(),prior);
  assert.deepEqual(s.historyUsage(),usage);
  assert.deepEqual(s.serialize(),bytes);
  return {command:command.kind,message};
}
test('WC-155 inserts an empty nested control beside a locked peer, with separate status and type',async()=>{
  const source=variant(shift,xml=>xml.replace('<w:id w:val="4304"/>','<w:id w:val="4304"/><w:lock w:val="sdtLocked"/>'));
  const s=open(shift,source),issues=await schema(s),initial=list(s);
  const parent=lookup(s,'4303').contentControlId;
  const afterParagraphId=state(s).blocks.find(b=>b.parentContentControlId===parent).id;
  const command={kind:'word.insertContentControl',afterParagraphId,controlType:'date',title:'Dispatch day',value:'',emptyPrompt:'请选择日期'};
  const refused=reject(s,{...command,emptyPrompt:'两行\n提示'},/one line/u);
  change(s,command);
  const id=state(s).contentControls.find(c=>c.title===command.title).id;
  const verify=current=>{
    const added=detailed(current,id),peer=detailed(current,'4304'),group=detailed(current,'4303');
    assert.equal(list(current).length,initial.length+1);
    assert.equal(list(current).filter(c=>c.id===added.id).length,1);
    assert.ok(!initial.some(c=>c.id===added.id));
    assert.equal(group.type,'repeating-section-item');
    assert.equal(group.parentContentControlId,lookup(current,'4302').contentControlId);
    assert.deepEqual([added.parentContentControlId,peer.parentContentControlId],[parent,parent]);
    assert.deepEqual([added.type,added.level,added.showingPlaceholder,added.text,added.lock],
      ['date','block',true,command.emptyPrompt,undefined]);
    assert.deepEqual([peer.type,peer.level,peer.showingPlaceholder,peer.lock,peer.text],
      ['plain-text','inline',undefined,'control','North intake']);
    assert.deepEqual(detailed(current,'4306').text,'South intake');
    return {added,peer,group};
  };
  const evidence=verify(s);
  const {result,after}=await save(s,source,'d067-insert',verify,issues);
  assert.deepEqual(result.changed,[main]);
  assert.match(strFromU8(after[main]),/<w:showingPlcHdr\s*\/>\s*<w:date>/u);
  artifact('wc155.json',{...result,...evidence,refused});
});

test('WC-157 removes the old selected dropdown key and persists the replacement key separately from its label',async()=>{
  const source=readFileSync(join(input,shift)),s=open(shift,source),issues=await schema(s);
  const old=detailed(s,'4301');
  assert.deepEqual([old.selectedValue,old.text],['continue','Continue']);
  const options=[{value:'hold',displayText:'暂停'},{value:'review-2',displayText:'安排复核'}];
  const command={kind:'word.updateContentControlOptions',contentControlId:old.id,options,selectedValue:options[1].value};
  const refused=reject(s,{...command,selectedValue:old.selectedValue},/include the selected value/u);
  change(s,command);
  const verify=current=>{
    const item=lookup(current,'4301'),agent=detailed(current,'4301');
    assert.deepEqual(item.listItems,options);
    for(const c of [item,agent])assert.deepEqual([c.selectedValue,c.text],['review-2','安排复核']);
    return agent;
  };
  const selected=verify(s);
  const {result,after}=await save(s,source,'d067-dropdown',verify,issues);
  assert.deepEqual(result.changed,[main]);
  const node=strFromU8(after[main]).match(/<w:dropDownList\b[\s\S]+?<\/w:dropDownList>/u)[0];
  assert.ok(!node.includes('continue'));
  assert.match(node,/w:lastValue="review-2"/u);
  assert.match(node,/w:value="review-2" w:displayText="安排复核"/u);
  artifact('wc157.json',{...result,old,selected,options,node,refused});
});

test('WC-156 distinguishes editing a bound value from removing its containing row on a user-authored form',async()=>{
  const name='docx-76-xml-control-mapping.docx',results=[];
  for(const [nameOfLock,lock] of [['contentLocked','content'],['sdtLocked','control']]){
    const source=variant(name,xml=>xml.replace(/<w:p><w:r><w:t xml:space="preserve">Reference:[\s\S]*?<\/w:p>/u,original=>{
      // Wrap the editable, unprotected reference in a new table. Each
      // variant has its own authored lock. Nothing is unlocked at runtime.
      const line=original.replace('<w:id w:val="76102"/>','<w:id w:val="76102"/><w:lock w:val="'+nameOfLock+'"/>');
      const row=p=>'<w:tr><w:tc>'+p+'</w:tc></w:tr>';
      return '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4200"/></w:tblGrid>'+row(line)+row('<w:p><w:r><w:t>Next</w:t></w:r></w:p>')+'</w:tbl>';
    }));
    const s=open(name,source),issues=await schema(s),before=detailed(s,'76102');
    assert.equal(before.lock,lock);
    assert.equal(before.binding.value,'HK-2601');
    const table=state(s).blocks.find(b=>b.type==='table');
    const remove={kind:'word.deleteTableRow',tableId:table.id,rowId:table.rows[0].id};
    const edit={kind:'word.updateContentControl',contentControlId:before.id,value:'HK-2602'};
    const refused=[];
    if(lock==='content')refused.push(reject(s,edit,/locked/u));
    else change(s,edit);
    refused.push(reject(s,remove,/locked/u));
    if(lock==='content')assert.equal(s.undo(),false);
    else {assert.equal(s.undo(),true);assert.equal(detailed(s,'76102').text,before.text);assert.equal(s.redo(),true)}
    const expected=lock==='content'?before.text:edit.value;
    assert.deepEqual(issues,[]);
    const verify=current=>{
      const agent=detailed(current,'76102'),item=lookup(current,'76102');
      assert.deepEqual([agent.lock,item.lock,agent.text,item.text,agent.binding.value,item.dataBinding.value],
        [lock,lock,expected,expected,expected,expected]);
      assert.equal(agent.binding.xpath,before.binding.xpath);
      assert.equal(agent.binding.connected,true);
      assert.equal(detailed(current,'76101').text,'Choose station');
      const rows=state(current).blocks.find(b=>b.type==='table').rows;
      assert.equal(rows.length,2);
      assert.equal(rows[1].cells[0].blocks[0].text,'Next');
      return agent;
    };
    const final=verify(s);
    const {result,after}=await save(s,source,'d119-'+lock,verify,issues);
    assert.deepEqual(result.changed.sort(),lock==='content'?[]:['customXml/item76.xml',main]);
    assert.ok(strFromU8(after[main]).includes('<w:lock w:val="'+nameOfLock+'"'));
    assert.ok(strFromU8(after['customXml/item76.xml']).includes('>'+expected+'<'));
    results.push({...result,before,final,refused});
  }
  artifact('wc156.json',results);
});

const customer='sample1-content-controls-e2e.docx',store='customXml/item1.xml';
const customerSource=()=>editableOrderSample(readFileSync(join(root,'__echoink_docx_e2e__',customer)));
const copyFirst=s=>({kind:'word.insertRepeatingSectionItem',contentControlId:lookup(s,'8200').contentControlId,
  itemIndex:0,position:'after',copy:true});
test('WC-159 refuses a different count of mapped elements before inserting a copied record',()=>{
  const report=[];
  for(const surplus of [false,true]){
    const parts=unzipSync(customerSource());
    const xml=strFromU8(parts[store]),last='<c:order><c:title>Pen</c:title></c:order>';
    assert.ok(xml.includes(last));
    parts[store]=strToU8(xml.replace(last,surplus?last+last:''));
    const s=open(customer,zipSync(parts));
    const {dataBinding,repeatingSection}=lookup(s,'8200');
    assert.equal(repeatingSection.itemCount,2);
    assert.equal(dataBinding.matchedNodeCount,surplus?3:1);
    const refusal=reject(s,copyFirst(s),/exactly one XML element/u);
    assert.equal(s.undo(),false);
    assert.equal(s.redo(),false);
    report.push({...refusal,items:2,xmlCount:dataBinding.matchedNodeCount});
    s.close();
  }
  artifact('wc159-refused.json',report);
});

function orderRows(s){
  const group=lookup(s,'8200'),all=state(s).contentControls;
  assert.equal(new Set(all.map(c=>c.contentControlId)).size,all.length);
  const rows=all.filter(c=>c.parentContentControlId===group.contentControlId);
  assert.equal(group.repeatingSection.itemCount,rows.length);
  assert.equal(group.dataBinding.matchedNodeCount,rows.length);
  assert.equal(group.text,rows.map(c=>c.text).join(''));
  const mapped=rows.map((row,index)=>{
    const children=all.filter(c=>c.parentContentControlId===row.contentControlId);
    assert.equal(children.length,1);
    const [child]=children;
    assert.equal(child.type,'plain-text');
    for(const c of [row,child]){
      assert.equal(c.repeatingSectionItemIndex,index);
      assert.equal(c.repeatingSectionParentId,group.contentControlId);
    }
    const agent=s.read({scope:'controls',id:child.contentControlId}).word.control;
    assert.equal(agent.parentContentControlId,row.contentControlId);
    assert.equal(agent.text,row.text);
    for(const binding of [agent.binding,child.dataBinding]){
      assert.equal(binding.xpath,group.dataBinding.xpath+'/c:title');
      assert.equal(binding.storeItemId,group.dataBinding.storeItemId);
      assert.equal(binding.prefixMappings,group.dataBinding.prefixMappings);
      assert.equal(binding.matchedNodeCount,rows.length);
      assert.equal(binding.connected,true);
      assert.equal(binding.customXmlPartPath,store);
      assert.equal(binding.value,row.text);
    }
    return {row:row.id,child:child.id,agent};
  });
  return mapped;
}
function checkStoredOrder(parts,rows){
  const xml=strFromU8(parts[main]),orders=strFromU8(parts[store]);
  const titles=[...orders.matchAll(/<c:title>([^<]*)<\/c:title>/gu)].map(m=>m[1]);
  assert.deepEqual(titles,rows.map(r=>r.agent.text));
  const ids=[...xml.matchAll(/<w:id w:val="(\d+)"/gu)].map(m=>m[1]);
  assert.equal(new Set(ids).size,ids.length);
  assert.deepEqual(ids.slice(-4),rows.slice(-2).flatMap(r=>[r.row,r.child]));
  const paragraphs=[...xml.matchAll(/w14:paraId="([^"]+)"/gu)].map(m=>m[1]);
  assert.equal(new Set(paragraphs).size,paragraphs.length);
  return {ids,titles};
}
for(const anonymous of [false,true])test('WC-159 copies the item and child with independent IDs and mapped XML, anonymous source = '+anonymous,async()=>{
  const parts=unzipSync(customerSource());
  if(anonymous)parts[main]=strToU8(strFromU8(parts[main]).replace('<w:id w:val="8201"/>','').replace('<w:id w:val="8211"/>',''));
  const source=anonymous?zipSync(parts):customerSource();
  const s=open(customer,source),initial=orderRows(s),prior=await schema(s);
  assert.deepEqual(initial.map(r=>r.agent.text),['Book','Pen']);
  if(anonymous)assert.equal(initial[0].child,undefined);
  const insertion=copyFirst(s);
  const invalid=reject(s,{...insertion,itemIndex:2},/out of range/u);
  change(s,insertion);
  const copied=orderRows(s);
  const clone=copied[1];
  const originalIds=initial.flatMap(r=>[r.row,r.child]);
  for(const id of [clone.row,clone.child]){
    assert.match(id,/^\d+$/u);
    assert.ok(!originalIds.includes(id));
  }
  assert.notEqual(clone.row,clone.child);
  const verify=(current,expected)=>{
    const items=orderRows(current);
    assert.deepEqual(items.map(i=>[i.row,i.child]),[initial[0],clone,initial[1]].map(i=>[i.row,i.child]));
    assert.deepEqual(items.map(i=>i.agent.text),['Book',expected,'Pen']);
  };
  // The supplied e2e file has repeated pre-existing property order / w15
  // diagnostics. Only a copy of those exact template paths may recur.
  const within='/w:sdt[4]/w:sdtContent/w:sdt[1]/';
  const expected=[];
  for(const [part,xpath] of prior){
    expected.push([part,xpath.replace('/w:sdt[4]/w:sdtContent/w:sdt[2]/','/w:sdt[4]/w:sdtContent/w:sdt[3]/')]);
  }
  const first=prior.filter(([,xpath])=>xpath.includes(within));
  const position=prior.findLastIndex(([,xpath])=>xpath.includes(within))+1;
  expected.splice(position,0,...first.map(([part,xpath])=>[part,xpath.replace(within,within.replace('[1]','[2]'))]));
  const name='mapped-'+(anonymous?'anonymous':'named');
  const firstSave=await save(s,source,name,current=>verify(current,'Book'),expected);
  assert.deepEqual(firstSave.result.changed.sort(),[store,main]);
  const stored=checkStoredOrder(firstSave.after,copied);
  const reopened=open(name+'.docx',readFileSync(join(out,name+'.docx')));
  change(reopened,{kind:'word.updateContentControl',contentControlId:clone.agent.id,value:'Pencil'});
  const updated=orderRows(reopened);
  const second=await save(reopened,firstSave.bytes,name+'-filled',current=>verify(current,'Pencil'),expected);
  assert.deepEqual(second.result.changed.sort(),[store,main]);
  const filled=checkStoredOrder(second.after,updated);
  artifact(name+'.json',{initial,copied,updated,prior,expected,stored,filled,invalid,
    output:[firstSave.result,second.result].map(({file,changed})=>({file,changed}))});
});
