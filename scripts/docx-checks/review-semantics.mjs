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
import { formFields } from '../docx-interactive-field-cases.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

const checkFiles = documentCheck('docx', 'review-semantics');
// Review and form semantics on fresh fixture copies. Build only the test input
// in XML. Every edit uses a typed AST command, including the second session.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx'),out=checkFiles.output;
const main='word/document.xml',glossary='word/glossary/document.xml';
const file='docx-39-west-reach-calibration-release.docx',prompts='docx-59-interactive-field-register.docx';
const report={tree:buildId(),sources:{},cases:[]};
const sha=b=>createHash('sha256').update(b).digest('hex');
const load=name=>{const bytes=readFileSync(join(input,name));report.sources[name]=sha(bytes);return bytes};
const get=(parts,name=main)=>strFromU8(parts[name]);
const prepared=(input,change)=>{
  const parts=unzipSync(load(input));
  const xml=change(get(parts),parts);parts[main]=strToU8(xml);return zipSync(parts);
};
const update=(s,command)=>{
  const a=s.ast(),initial=s.serialize(),change=s.apply(command),b=s.ast();
  if(change.changed){
    assert.notEqual(a,b);assert.ok(s.undo());assert.equal(s.ast(),a);
    assert.deepEqual(s.serialize(),initial);assert.ok(s.redo());assert.equal(s.ast(),b);
  }else assert.equal(s.ast(),a);
  return change;
};
const refuse=(s,command,pattern)=>{
  const a=s.ast(),initial=s.serialize(),state=s.state();
  assert.throws(()=>s.apply(command),pattern);assert.equal(s.ast(),a);assert.deepEqual(s.serialize(),initial);assert.deepEqual(s.state(),state);
};
async function cold(s,id,read){
  const before=read(s),bytes=s.save(),issues=(await s.validateSchema()).issues;
  if(id.startsWith('WF'))assert.deepEqual(issues,[]);
  writeFileSync(join(out,id+'.docx'),bytes)
  const fresh=open(id+'.docx',readFileSync(join(out,id+'.docx')));
  assert.deepEqual(read(fresh),before);
  const after=(await fresh.validateSchema()).issues;assert.deepEqual(after,issues);
  report.cases.push({id,sha:sha(bytes),values:before,issues:issues.map(({part,detail})=>[part,detail])});
  s.close();return fresh;
}
after(()=>{writeFileSync(join(out,'review.json'),JSON.stringify(report,null,2)+'\n')});
const state=s=>s.ast().word;
const controls=s=>state(s).contentControls;
const find=(s,id)=>controls(s).find(c=>c.id===id);
const value=(s,id,value)=>update(s,{kind:'word.updateContentControl',contentControlId:find(s,id).contentControlId,value});

test('RV-11 explicit empty entry, no entry and date placeholder have distinct state',async()=>{
  const name='docx-06-content-controls.docx';
  let s=open(name,load(name));
  const options=[{value:'wait',displayText:'待复核'},{value:'',displayText:'无判定'}];
  const choose=items=>({kind:'word.updateContentControlOptions',contentControlId:find(s,'702').contentControlId,options:items,selectedValue:''});
  refuse(s,choose([...options,options[1]]),/unique/u);
  update(s,choose(options));
  const read=s=>[find(s,'702').selectedValue,find(s,'702').text,!!find(s,'702').showingPlaceholder,find(s,'702').listItems];
  assert.deepEqual(read(s),['','无判定',false,options]);
  const xml=get(unzipSync(s.serialize()));
  assert.match(xml,/w:lastValue=""/u);
  s=await cold(s,'RV11-empty',read);
  value(s,'702','wait');assert.deepEqual(read(s),['wait','待复核',false,options]);
  value(s,'702','');assert.deepEqual(read(s),['','无判定',false,options]);
  const trimmed=options.slice(0,1);
  update(s,{...choose(trimmed),selectedValue:'wait'});
  value(s,'702','');assert.deepEqual(read(s),[undefined,'',false,trimmed]);
  s=await cold(s,'RV11-removed',read);s.close();
});
test('RV-11 preserve timezone and format local leap day independently of custom checkbox symbols',async()=>{
  const source=prepared(file,xml=>xml.replace('09:30:00Z','09:30:00+08:00')
    .replace('w14:val="2610"','w14:val="25CB"').replace('w14:val="2612"','w14:val="25CF"'));
  let s=open(file,source);
  const read=s=>{const day=find(s,'3903'),box=find(s,'3905');return [day.date,day.text,box.checked,box.text]};
  refuse(s,{kind:'word.updateContentControl',contentControlId:find(s,'3903').contentControlId,value:'2027-02-29'},/date|calendar/iu);
  for(const [checked,day,text,symbol] of [[false,'2028-02-29','29 Feb 2028','○'],[true,'2028-03-01','01 Mar 2028','●']]){
    value(s,'3903',day);
    update(s,{kind:'word.updateContentControl',contentControlId:find(s,'3905').contentControlId,checked});
    const [date,...actual]=read(s);assert.deepEqual(actual,[text,checked,symbol]);
    assert.equal(date.fullDate,day+'T09:30:00+08:00');assert.equal(date.language,'en-GB');
    const xml=get(unzipSync(s.serialize()));
    assert.ok(xml.includes('w:ascii="Segoe UI Symbol"')&&xml.includes('>'+symbol+'</w:t>'));
    s=await cold(s,'RV11-symbol-'+checked,read);
  }
  s.close();
});
test('RV-11 copying a repeating picture and replacing only its clone keeps both independent drawings',async()=>{
  const original=load(file),media='word/media/calibration-seal.png';
  const parts=unzipSync(original),bytes=unzipSync(load('docx-23-valve-marker-pictures.docx'))['word/media/image1.png'];
  const wrap=(id,type,content)=>'<w:sdt><w:sdtPr><w:id w:val="'+id+'"/><w15:'+type+'/></w:sdtPr><w:sdtContent>'+content+'</w:sdtContent></w:sdt>';
  const source=prepared(file,xml=>xml.replace(/<w:p w14:paraId="39100002">[\s\S]*?<\/w:p>/u,p=>wrap(3990,'repeatingSection',wrap(3991,'repeatingSectionItem',p))));
  let s=open(file,source);
  const copy={kind:'word.insertRepeatingSectionItem',contentControlId:find(s,'3990').contentControlId,itemIndex:0,position:'after',copy:true};
  const read=s=>{
    const ids=controls(s).map(c=>c.id);assert.equal(ids.length,new Set(ids).size);
    const runs=state(s).blocks.flatMap(p=>p.runs??[]).filter(r=>r.image);
    const rows=runs.map(r=>({id:r.image.drawingId,resource:r.image.resourceId,control:r.contentControl.id}));
    assert.equal(rows.length,2);assert.notEqual(rows[0].id,rows[1].id);assert.notEqual(rows[0].control,rows[1].control);
    return rows;
  };
  update(s,copy);const [a,b]=read(s);
  assert.equal(a.resource,b.resource);
  s=await cold(s,'RV11-copy',read);
  update(s,{kind:'word.replaceImage',drawingId:b.id,fileName:'marker.png',mimeType:'image/png',base64:Buffer.from(bytes).toString('base64')});
  const [first,second]=read(s);assert.deepEqual(first,a);assert.notEqual(first.resource,second.resource);
  const updated=unzipSync(s.serialize());assert.deepEqual(updated[media],parts[media]);
  assert.ok(Object.values(updated).some(v=>sha(v)===sha(bytes)));
  s=await cold(s,'RV11-replaced',read);s.close();
});

const fields=s=>state(s).fields;
const cache=s=>fields(s).map(f=>({code:f.instruction,kind:f.representation,locked:!!f.locked,result:f.result,form:f.legacyForm}));
const esc=v=>v.replaceAll('&','&amp;').replaceAll('"','&quot;');
const wrap=(op,result,{style='complex',data='',lock=false}={})=>{
  const lockTag=lock?' w:fldLock="1"':'';
  const cache=result?'<w:r><w:t>'+result+'</w:t></w:r>':'';
  if(style==='simple')return '<w:p><w:fldSimple w:instr="'+esc(op)+'"'+lockTag+'>'+cache+'</w:fldSimple></w:p>';
  return '<w:p><w:r><w:fldChar w:fldCharType="begin"'+lockTag+'>'+data+'</w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> '+esc(op)+' </w:instrText></w:r>'+
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'+cache+'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
};
const body=(rows,custom=()=>{})=>prepared(prompts,(xml,parts)=>{
  // Explicit percent is absent from the original D092 zoom settings.
  const settings='word/settings.xml';
  parts[settings]=strToU8(get(parts,settings).replace('<w:zoom ','<w:zoom w:percent="100" '));
  custom(parts);
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,()=>'<w:body>'+rows.join('')+'</w:body>');
});
const form=(type,props,active=true)=>'<w:ffData><w:name w:val="Review"/><w:enabled w:val="'+Number(active)+'"/><w:'+type+'>'+props+'</w:'+type+'></w:ffData>';
const refresh=(s,extras={})=>update(s,{kind:'word.refreshFields',report:true,...extras}).diagnostics.map(d=>d.reason);
const fill=(s,value,i=0)=>({kind:'word.updateField',fieldId:fields(s)[i].id,result:value});
const result=s=>fields(s).map(f=>f.result);
const check='<w:sizeAuto/><w:default w:val="1"/>';
const list='<w:default w:val="1"/><w:listEntry w:val="North"/><w:listEntry w:val="South"/><w:listEntry w:val="West"/>';
const number='<w:type w:val="number"/><w:default w:val="42"/><w:maxLength w:val="3"/>';
const old='OLD';
for(const [key,code,type,properties,initial,later,invalid,reason] of [
  ['WF020','FORMCHECKBOX','checkBox',check,'☒','☐','check',/checkbox/iu],
  ['WF021','FORMDROPDOWN','ddList',list,'South','North','Unknown',/dropdown/iu],
  ['WF022','FORMTEXT','textInput',number,'42','187','abc',/type or length/iu],
])test(key+' legacy field data only belongs to the complex begin, disable and lock keep caches',async()=>{
  const rows=[wrap(code,'',{data:form(type,properties)}),wrap(code,old,{data:form(type,properties,false)}),
    wrap(code,old,{data:form(type,properties),lock:true}),wrap(code,old,{style:'simple'}),wrap(code,old),wrap(code,old,{style:'simple',lock:true})];
  let s=open(prompts,body(rows));
  const reasons=refresh(s);
  assert.deepEqual(reasons,['field-updated','field-unsupported-or-unresolved','field-locked','field-unsupported-or-unresolved','field-unsupported-or-unresolved','field-locked']);
  assert.deepEqual(result(s),[initial,old,old,old,old,old]);
  refuse(s,fill(s,invalid),reason);refuse(s,fill(s,later,1),/disabled/u);refuse(s,fill(s,later,2),/unlock/iu);
  if(type==='textInput')refuse(s,fill(s,'1234'),reason);
  update(s,fill(s,later));assert.equal(result(s)[0],later);
  const data=fields(s)[0].legacyForm;
  const view=s.read({scope:'fields',id:fields(s)[0].id,offset:1,limit:1}).word.field.legacyForm;
  assert.equal(view.type,data.type);assert.equal(view.enabled,true);
  if(data.options)assert.deepEqual(view.options.items,['South']);
  if(data.checked!==undefined)assert.equal(view.checked,data.checked);
  if(data.maxLength)assert.equal(view.maxLength,data.maxLength);
  if(type==='checkBox'){assert.equal(data.defaultValue,true);assert.equal(data.checked,false)}
  if(type==='ddList'){assert.equal(data.defaultIndex,1);assert.equal(data.selectedIndex,0)}
  if(type==='textInput'){assert.equal(data.maxLength,3);assert.equal(data.inputType,'number')}
  s=await cold(s,key+'-current',cache);
  const plan=refresh(s);assert.equal(plan[0],'field-unchanged');assert.equal(result(s)[0],later);
  update(s,fill(s,initial));s=await cold(s,key+'-reset',cache);
  assert.deepEqual(result(s),[initial,old,old,old,old,old]);
  report.cases.push({id:key+'-plan',reasons,plan});s.close();
});
test('WF021 a deleted dropdown candidate at a surviving index cannot retarget the next label',async()=>{
  const rows=[wrap('FORMDROPDOWN','South',{data:form('ddList','<w:result w:val="1"/>'+list.replace('<w:listEntry w:val="South"/>',''))})];
  let s=open(prompts,body(rows));assert.equal(fields(s)[0].legacyForm.options[1],'West');
  assert.deepEqual(refresh(s),['field-unsupported-or-unresolved']);assert.deepEqual(result(s),['South']);
  s=await cold(s,'WF021-removed',cache);update(s,fill(s,'West'));s=await cold(s,'WF021-reselected',cache);
  assert.deepEqual(result(s),['West']);assert.equal(fields(s)[0].legacyForm.selectedIndex,1);s.close();
});
test('WF022 invalid default, invalid calendar day and protected form cannot be filled as generic field caches',async()=>{
  const bad=number.replace('42','1234'),calendar='<w:type w:val="date"/><w:default w:val="2028-02-29"/>';
  const rows=[wrap('FORMTEXT','',{data:form('textInput',bad)}),wrap('FORMTEXT','',{data:form('textInput',calendar)})];
  let s=open(prompts,body(rows));assert.deepEqual(refresh(s),['field-unsupported-or-unresolved','field-updated']);
  assert.deepEqual(result(s),['','2028-02-29']);refuse(s,fill(s,'2027-02-29',1),/type or length/iu);
  update(s,fill(s,'2028-03-01',1));s=await cold(s,'WF022-valid-date',cache);
  update(s,fill(s,'84'));s=await cold(s,'WF022-valid-number',cache);s.close();
  const bytes=body(rows,p=>{
    const key='word/settings.xml';p[key]=strToU8(get(p,key).replace('<w:defaultTabStop','<w:documentProtection w:edit="forms" w:enforcement="1"/><w:defaultTabStop'));
  });
  s=open(prompts,bytes);assert.ok(state(s).settings.documentProtection.enforcement);
  refuse(s,fill(s,'99'),/窗体保护|保护|protected/iu);s=await cold(s,'WF022-protected',cache);s.close();
});

test('RV-08 moving a reference across the bookmarked note changes NOTEREF while a custom symbol stays literal',async()=>{
  const name='docx-52-caption-note-register.docx';
  const marker='<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="8"/></w:r>';
  const source=prepared(name,xml=>xml.replace(marker,'<w:bookmarkStart w:id="308" w:name="Note8"/>'+marker+'<w:bookmarkEnd w:id="308"/>')
    .replace('<w:body>','<w:body>'+wrap('NOTEREF Note8',old,{style:'simple'})+wrap('NOTEREF Note8',old)));
  let s=open(name,source);
  const read=s=>({fields:cache(s).filter(f=>f.code==='NOTEREF Note8'),markers:state(s).blocks.flatMap(p=>(p.runs??[]).filter(r=>r.noteReference)
    .map(r=>[p.id,r.noteReference.noteType,r.noteReference.noteId,r.noteReference.customMark]))});
  const check=expected=>{
    const targets=fields(s).filter(f=>f.instruction==='NOTEREF Note8');
    const plan=refresh(s,{fieldIds:targets.map(f=>f.id)});
    assert.deepEqual(read(s).fields.map(f=>f.result),[expected,expected]);
    report.cases.push({id:'RV08-'+expected,plan,...read(s)});
  };
  check('2');
  const pid=prefix=>state(s).blocks.find(p=>p.text?.startsWith(prefix)).id;
  const start=pid('The control '),end=pid('The shift ha');
  update(s,{kind:'word.insertNote',noteType:'footnote',paragraphId:start,offset:3,customMark:'※',text:'Manual'});
  const custom=state(s).footnotes.find(n=>n.text.includes('Manual')).id;
  check('2');
  const move=(noteId,paragraphId,offset)=>update(s,{kind:'word.updateNote',noteType:'footnote',noteId,moveTo:{paragraphId,offset}});
  move('7',end,1);check('1');
  s=await cold(s,'RV08-ref',read);
  move(custom,end,6);check('1');
  assert.deepEqual(read(s).markers.find(r=>r[2]===custom),[end,'footnote',custom,'※']);
  move('7',start,3);check('2');s=await cold(s,'RV08-restored',read);s.close();
});

for(const style of ['simple','complex']){
  test('WF003 '+style+' ASK and REF use the same bookmark including a second answer',async()=>{
    const rows=[wrap('ASK Mark "Question"',old,{style}),wrap('REF Mark',old,{style}),
      wrap('REF Mark','Signed',{style,lock:true}),wrap('ASK Fixed "Question"',old,{style,lock:true})];
    let s=open(prompts,body(rows));
    const answer=(answer,i=0)=>({kind:'word.answerFieldPrompt',fieldId:fields(s)[i].id,answer});
    const read=s=>({marks:state(s).bookmarks.map(m=>[m.name,m.startParagraphId,m.endParagraphId]),fields:cache(s)});
    for(const next of ['Week 27','Week 30']){
      refuse(s,answer('\u0000'),/invalid/iu);refuse(s,answer(next,3),/unlocked/u);
      update(s,answer(next));assert.deepEqual(result(s),[next,next,'Signed',old]);
      const plan=refresh(s);assert.deepEqual(plan,['field-unchanged','field-unchanged','field-locked','field-locked']);
      assert.deepEqual(read(s).marks,[['Mark',fields(s)[0].paragraphId,fields(s)[0].paragraphId]]);
      update(s,fill(s,'stale',1));refresh(s,{fieldIds:[fields(s)[1].id]});assert.equal(result(s)[1],next);
      s=await cold(s,'WF003-'+style+'-'+next.slice(-2),read);
      report.cases.push({id:'WF003-plan-'+style,plan});
    }
    s.close();
  });
  test('WF005/006 '+style+' glossary candidates, rich runs, locked fields and absent names survive two saves',async()=>{
    const list='AUTOTEXTLIST "Choose" \\s "Heading 1"';
    const op='AUTOTEXT Name';
    const rows=[wrap(op,old,{style}),wrap(op,old,{style,lock:true}),wrap('AUTOTEXT Gone',old,{style}),
      wrap(list,old,{style}),wrap(list,old,{style,lock:true})];
    const missing=open(prompts,body(rows));
    assert.equal(refresh(missing)[0],'field-unsupported-or-unresolved');
    assert.equal(result(missing)[0],old);
    const absent=await cold(missing,'WF005-absent-'+style,cache);
    assert.equal(refresh(absent)[0],'field-unsupported-or-unresolved');assert.equal(result(absent)[0],old);
    (await cold(absent,'WF005-still-absent-'+style,cache)).close();
    const initial=body(rows,parts=>{parts[glossary]=strToU8(get(parts,glossary)
      .replace('Inspect lower platform','Name')
      .replace('<w:t>Check the lower access platform.</w:t>','<w:rPr><w:b/><w:color w:val="123456"/></w:rPr><w:t>Gate</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>05</w:t>'))});
    const read=s=>({fields:cache(s),runs:state(s).blocks[0].runs.map(r=>[r.text,!!r.bold,!!r.italic,r.color])});
    let s=open(prompts,initial);
    const plan=refresh(s);
    assert.deepEqual(plan,['field-updated','field-locked','field-unsupported-or-unresolved','field-unchanged','field-locked']);
    assert.deepEqual(result(s),['Gate05',old,old,old,old]);
    const runs=read(s).runs;assert.deepEqual(runs[0],['Gate',true,false,'#123456']);
    assert.equal(runs[1][2],true);assert.equal(runs[1][0],'05');
    for(const index of [1,0]){
      const edit=(i,n=3)=>({kind:'word.selectAutoTextFieldEntry',entryId:state(s).glossary[i].id,fieldId:fields(s)[n].id});
      refuse(s,edit(2),/unavailable/u);refuse(s,edit(index,4),/unlocked/u);
      update(s,edit(index));const choice=index?'Check the central landing.':'Gate05';
      assert.equal(result(s)[3],choice);
      assert.deepEqual(refresh(s),['field-unchanged','field-locked','field-unsupported-or-unresolved','field-unchanged','field-locked']);
      assert.equal(result(s)[3],choice);s=await cold(s,'WF005-006-'+style+'-'+index,read);
    }
    report.cases.push({id:'WF005-006-plan-'+style,plan});s.close();
  });
}

for(const style of ['simple','complex'])test('WF019 '+style+' FILLIN default and explicit answers across two local merge sessions',async()=>{
  const rows=[wrap('MERGEFIELD Key',old,{style}),wrap('FILLIN "Question" \\o',old,{style}),
    wrap('FILLIN "Desk" \\d "Station 7"','Station 6',{style}),wrap('FILLIN "Fixed"','Signed',{style,lock:true})];
  let s=open(prompts,body(rows));
  const answer=(answer,index=1)=>({kind:'word.answerFieldPrompt',fieldId:fields(s)[index].id,answer});
  update(s,{kind:'word.setMailMergeSource',sourceName:'sites.csv',dataBase64:Buffer.from('Key\r\nNorth\r\nSouth').toString('base64')});
  assert.equal(fields(s)[1].interactive.once,true);
  refuse(s,answer('X',3),/unlocked/u);refuse(s,answer('\u0001'),/invalid/iu);
  update(s,answer('Pass 1'));update(s,answer('',2));
  const plans=[];
  for(const index of [0,1]){
    const keys=['North','South'],request={rows:[0,1],index};
    if(index)update(s,answer('Station 8',2));
    const expected=[keys[index],'Pass 1',index?'Station 8':'Station 7','Signed'];
    const original=s.serialize();
    const preview=s.previewMailMerge(request);
    assert.deepEqual(preview.word.blocks.map(b=>b.text),expected);
    assert.deepEqual(s.serialize(),original);
    const plan=refresh(s,{mailMerge:request});
    assert.deepEqual(result(s),expected);assert.equal(plan[1],'field-unchanged');assert.equal(plan[3],'field-locked');
    plans.push({plan,index,expected});
    s=await cold(s,'WF019-'+style+'-'+index,cache);
  }
  const before=s.serialize(),record=s.exportMailMerge({destination:'combined',rows:[0,1]});
  const merged=open('combined.docx',Buffer.from(record.base64,'base64'));
  const lines=state(merged).blocks.map(b=>b.text);
  assert.equal(lines.filter(t=>t==='Pass 1').length,2);assert.equal(lines.filter(t=>t==='Signed').length,2);
  assert.ok(lines.includes('North')&&lines.includes('South'));assert.deepEqual(s.serialize(),before);
  report.cases.push({id:'WF019-plan-'+style,plans,lines});
  s.close();merged.close();
});

test('D022 wrap body controls, reject reversed and protected ranges, keep a usable template',async()=>{
  const name='docx-06-content-controls.docx';
  const s=open(name,load(name)),firstControlId=find(s,'700').contentControlId,lastControlId=find(s,'701').contentControlId;
  const wrap={kind:'word.insertContentControl',controlType:'repeating-section',title:'巡查记录',value:'',firstControlId,lastControlId};
  refuse(s,{...wrap,firstControlId:lastControlId,lastControlId:firstControlId},/顺序/u);
  const lock={kind:'word.updateContentControlOptions',contentControlId:firstControlId,contentLocked:true};
  update(s,lock);refuse(s,wrap,/unlock/iu);
  refuse(s,{kind:'word.updateContentControl',contentControlId:firstControlId,value:'blocked'},/locked/u);
  update(s,{...lock,contentLocked:false});update(s,wrap);
  const read=s=>controls(s).map(c=>[c.id,c.type,c.parentContentControlId,c.title,c.text,c.date?.fullDate,c.lock]);
  const group=controls(s).find(c=>c.type==='repeating-section');
  const contentControlId=group.contentControlId;
  const remove={kind:'word.deleteRepeatingSectionItem',contentControlId,itemIndex:0};
  refuse(s,remove,/模板/u);refuse(s,lock,/top-level/u);
  update(s,{kind:'word.insertRepeatingSectionItem',contentControlId,itemIndex:0,position:'after',copy:false});
  const next=controls(s).find(c=>c.title==='复核日期'&&c.repeatingSectionItemIndex===1);
  assert.equal(next.date.fullDate,undefined);assert.equal(next.text,'');assert.equal(find(s,'701').text,'2026-11-25');
  value(s,next.id,'2028-02-29');
  const opened=await cold(s,'D022-expanded',read);update(opened,remove);
  assert.equal(controls(opened).find(c=>c.type==='date').text,'2028-02-29');
  assert.equal(find(opened,'702').text,'待检查');refuse(opened,remove,/模板/u);
  (await cold(opened,'D022-after-removal',read)).close();
});

test('RV-11 date insertion with a local time keeps the authored offset and calendar day',async()=>{
  const name='docx-06-content-controls.docx',s=open(name,load(name));
  const date='2028-02-29T23:50:00-03:00';
  const command={kind:'word.insertContentControl',afterParagraphId:state(s).blocks[0].id,
    title:'回访',controlType:'date',dateFormat:'yyyy年M月d日',value:date};
  refuse(s,{...command,dateFormat:'bad'},/format/u);
  update(s,command);
  const read=s=>{const c=controls(s).find(x=>x.title==='回访');return [c.date.fullDate,c.text]};
  assert.deepEqual(read(s),[date,'2028年2月29日']);
  (await cold(s,'RV11-local-time',read)).close();
});

test('WF020–022 only value-only form fills may change enabled fields in a protected form',async()=>{
  for(const protection of ['','forms','readOnly','comments','trackedChanges']){
    let s=open(prompts,formFields(load(prompts),protection));
    const write=(i,value)=>({kind:'word.fillLegacyFormField',fieldId:fields(s)[i].id,value});
    assert.deepEqual(result(s),['☒','South','42','☒','45','Cached']);
    if(protection && protection!=='forms'){
      refuse(s,write(0,'☐'),/只读|批注|强制修订/u);s.close();continue;
    }
    if(protection)refuse(s,fill(s,'12',2),/窗体保护/u);
    for(const extra of [{instruction:'TIME'},{locked:false},{result:'99'},{fieldId:'missing'}]){
      refuse(s,{...write(2,'84'),...extra},/only a field id|not found/u);
    }
    refuse(s,write(5,'88'),/unlocked DOCX form/u);
    refuse(s,write(3,'☐'),/disabled/u);
    refuse(s,write(4,'44'),/unlocked DOCX form/u);
    refuse(s,write(2,'1234'),/type or length/u);
    refuse(s,write(2,'xxx'),/type or length/u);
    refuse(s,write(1,'South'),/dropdown/u);
    refuse(s,write(0,'false'),/checkbox/u);
    update(s,write(0,'☐'));update(s,write(1,'North'));update(s,write(2,'187'));
    s=await cold(s,'WF020-022-'+(protection||'author'),cache);
    assert.deepEqual(result(s),['☐','North','187','☒','45','Cached']);
    assert.equal(fields(s)[0].legacyForm.checked,false);
    assert.equal(fields(s)[0].legacyForm.defaultValue,true);
    assert.equal(fields(s)[1].legacyForm.selectedIndex,0);
    if(protection)assert.equal(state(s).settings.documentProtection.edit,protection);
    s.close();
  }
});
test('WF021 invalid indexes fall back to authored default then first item, unrelated properties cannot enable a fill',()=>{
  const rows=[wrap('FORMDROPDOWN','',{data:form('ddList','<w:result w:val="8"/>'+list)}),
    wrap('FORMDROPDOWN','',{data:form('ddList',list.replace('w:val="1"','w:val="8"'))}),
    wrap('REF Missing','Cached',{data:form('textInput',number)})];
  const s=open(prompts,body(rows));
  assert.equal(fields(s)[2].legacyForm,undefined);
  refuse(s,{kind:'word.fillLegacyFormField',fieldId:fields(s)[2].id,value:'77'},/unlocked DOCX form/u);
  refresh(s);assert.deepEqual(result(s),['South','North','Cached']);s.close();
});

for(const style of ['simple','complex'])test('WF019 '+style+' scoped prompt answers follow selected rows without touching the template',()=>{
  const rows=[wrap('MERGEFIELD Key','Cached',{style}),wrap('FILLIN "Question" \\o','Old',{style}),
    wrap('FILLIN "Desk" \\d "Station 7"','Old desk',{style}),wrap('FILLIN','Blank',{style}),
    wrap('FILLIN "Fixed"','Signed',{style,lock:true})];
  const s=open(prompts,body(rows));
  update(s,{kind:'word.setMailMergeSource',sourceName:'sites.csv',dataBase64:Buffer.from('Key\r\nNorth\r\nSouth').toString('base64')});
  const before=s.ast(),bytes=s.serialize(),stateBefore=s.state();
  const [,once,desk,empty,locked]=fields(s);
  const fillInAnswers={[once.id]:['Shared'],[desk.id]:['Gate 1',''],[empty.id]:['Shift 1','Shift 2']};
  const request={rows:[1,0],fillInAnswers};
  assert.equal(empty.interactive.kind,'fill');
  for(const [index,expected] of [['South','Shared','Gate 1','Shift 1','Signed'],['North','Shared','Station 7','Shift 2','Signed']].entries()){
    const preview=s.previewMailMerge({...request,index});
    assert.deepEqual(preview.word.blocks.map(p=>p.text),expected);
  }
  const exportCombined=opts=>s.exportMailMerge({...opts,destination:'combined'});
  for(const bad of [{[locked.id]:['changed','changed']},{[desk.id]:['only one']},{[empty.id]:['\u0001','ok']},{[once.id]:['1','2']}]){
    assert.throws(()=>exportCombined({...request,fillInAnswers:{...fillInAnswers,...bad}}),/answer|prompt/iu);
  }
  const combined=Buffer.from(exportCombined(request).base64,'base64');
  const saved=open('merged.docx',combined),lines=state(saved).blocks.map(b=>b.text).filter(Boolean);
  assert.deepEqual(lines,['South','Shared','Gate 1','Shift 1','Signed','North','Shared','Station 7','Shift 2','Signed']);
  const next=s.previewMailMerge({rows:[0,1],index:1});
  assert.deepEqual(next.word.blocks.map(p=>p.text),['South','Old','Old desk','Blank','Signed']);
  assert.equal(s.ast(),before);assert.deepEqual(s.state(),stateBefore);assert.deepEqual(s.serialize(),bytes);
  writeFileSync(join(out,'WF019-prompt-'+style+'.docx'),combined);
  report.cases.push({id:'WF019-prompt-'+style,lines});saved.close();s.close();
});
