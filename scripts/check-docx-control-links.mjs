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
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {installed} from './document-check.mjs';
import {select,setup,clean,open,source} from './docx-session-command.mjs';
import {fixture,form,main,linkPart,id,facts,checkRemoval} from './docx-control-links-fixture.mjs';
const key='controls';
const remove=n=>({kind:'word.removeContentControl',contentControlId:id(n)});
const props=(n,fields)=>({kind:'word.updateContentControlOptions',contentControlId:id(n),...fields});
const group={kind:'word.insertContentControl',controlType:'group',title:'Readings',value:'',firstControlId:id(700),lastControlId:id(701)};
const fill=(n,value)=>({kind:'word.updateContentControl',contentControlId:id(n),value});
const read=async({w,ui,query})=>{
  const rows=clean(facts(w));assert.deepEqual(clean(facts(ui)),rows);
  for(const row of rows){
    const detail=(await query('controls',{id:id(row.id)})).control;
    for(const k of ['title','tag','lock','parentContentControlId'])assert.deepEqual(detail[k],row[k]);
    const ext=row.webExtension;
    assert.deepEqual(detail.webExtension,ext?.bindings?{...ext,count:ext.bindings.length}:ext);
  }
  return {rows,body:w.blocks.map(b=>b.text)};
};
const full=(ast,value)=>assert.deepEqual(clean(facts(ast.word)),value.rows);
const invalid=[remove('999'),props(700,{title:'No\nline'}),props(700,{tag:'X'.repeat(256)}),props(700,{controlLocked:'true'})];
for(const [label,n] of [['created',700],['linked',701]]){
  select(key,'D013',label,()=>({archive:true,command:remove(n),invalid,parts:[main,linkPart],read,full,
    verify(a,b){
      const [created,linked,off]=a.value.rows.map(r=>r.webExtension);
      assert.equal(created.state,'created');assert.equal(created.linked,false);
      assert.equal(linked.state,'linked');assert.equal(off.state,'unbound');assert.equal(off.linked,true);
      assert.deepEqual(created.bindings.map(t=>t.id),['station','station-print']);assert.equal(linked.bindings[0].id,'date');
      assert.deepEqual(b.value.rows,a.value.rows.filter(r=>r.id!==String(n)));
      assert.deepEqual(a.value.body,b.value.body);
      return b.value.rows;
    },
    inspect:(bytes,initial,mode)=>checkRemoval(initial,bytes,n,mode),
  }),fixture);
}
select(key,'D013','lock',(s)=>({archive:true,read,full,invalid,
  command:props(700,{title:'Record',tag:'R-301',controlLocked:true,contentLocked:false}),
  verify(a,b){
    assert.deepEqual(b.value.rows[0],{...a.value.rows[0],title:'Record',tag:'R-301',lock:'control'});
    assert.deepEqual(b.value.body,a.value.body);return b.value.rows[0];
  },
}),fixture);
select(key,'D013','editable',s=>{
  setup(s,props(700,{controlLocked:true}));
  return {archive:true,read,full,invalid:[remove(700)],command:fill(700,'A-171'),
    verify(a,b){assert.deepEqual(b.value.rows[0],{...a.value.rows[0],text:'A-171'});return b.value.rows[0]}};
},fixture);
select(key,'D013','sealed',s=>{
  setup(s,props(700,{contentLocked:true}));
  return {archive:true,read,full,invalid:[fill(700,'A-171')],command:remove(700),parts:[main,linkPart],
    verify(a,b){assert.deepEqual(a.value.body,b.value.body);assert.equal(a.value.rows[0].lock,'content');return b.value.rows}};
},fixture);
select(key,'D013','group',()=>({archive:true,read,full,invalid:[{...group,lastControlId:id(700)},{...group,lastControlId:id(700),firstControlId:id(701)}],
  command:group,verify(a,b){
    const [owner,x,y,z]=b.value.rows;
    assert.equal(owner.type,'group');
    assert.deepEqual([x.parentContentControlId,y.parentContentControlId],[id(owner.id),id(owner.id)]);
    assert.deepEqual(z,a.value.rows[2]);assert.deepEqual(a.value.body,b.value.body);
    return b.value.rows;
  },
}));
select(key,'D013','ungroup',(s,w)=>{
  const original=clean(facts(w));setup(s,group);
  return {archive:true,read,full,invalid:[remove(700),remove(701)],command:remove(s.ast().word.contentControls[0].id),
    verify(a,b){assert.deepEqual(a.value.body,b.value.body);assert.deepEqual(b.value.rows,original);return b.value.rows}};
});
select(key,'D052','existing',()=>({archive:true,read,full,invalid:[remove(3908),remove(3906),fill(3908,'Denied')],command:remove(3907),
  verify(a,b){
    const officer=b.value.rows.find(r=>r.id==='3908');
    assert.equal(officer.lock,'both');assert.equal(officer.parentContentControlId,undefined);
    assert.equal(officer.text,'M. Adebayo');assert.deepEqual(a.value.body,b.value.body);return officer;
  },
}));
import {lockCopy,controlRuns} from './docx-control-links-fixture.mjs';
const typedCommand={kind:'word.updateContentControl',contentControlId:id(3906),range:{
  startOffset:0,endOffset:4,format:{italic:true},formatOnly:true}};
function layout(w) {
  const control=w.contentControls.find(c=>c.id==='3906');
  return clean({text:control.text,lock:control.lock,permitted:control.formattingAllowed,runs:controlRuns(w,3906)});
}
for(const [name,allowed,lock] of [['rich-content','true','contentLocked'],['rich-both','1','sdtContentLocked'],
    ['rich-no','off','contentLocked'],['rich-retain','true','sdtLocked']]){
  const formatting=name==='rich-content'||name==='rich-both',fixed=name==='rich-retain';
  const bad=[{...typedCommand,value:'X'},{...typedCommand,range:{...typedCommand.range,text:'X'}}];
  if(!fixed)bad.push(fill(3906,'Not allowed'));
  if(!formatting&&!fixed)bad.push(typedCommand);
  const command=formatting?typedCommand:fixed?fill(3906,'Allowed'):props(3906,{title:'Still locked'});
  select('controls','D052',name,()=>({archive:true,invalid:bad,command,
    async read({w,ui,query}){
      const state=layout(w);assert.deepEqual(layout(ui),state);
      const {control}=await query('controls',{id:id(3906)});
      assert.equal(control.formattingAllowed,state.permitted);
      return {...state,title:control.title};
    },
    verify(a,b){
      assert.equal(a.value.permitted,formatting?true:fixed?undefined:false);
      assert.equal(a.value.lock,b.value.lock);
      if (formatting){
        assert.equal(a.value.text,b.value.text);assert.equal(a.value.runs[0][2],false);
        assert.deepEqual(b.value.runs[0].slice(0,3),['Keep',true,true]);
        assert.deepEqual(b.value.runs[1].slice(0,3),[' lock closed',true,false]);
        assert.deepEqual(a.value.runs[1],b.value.runs[2]);
      }else if(fixed)assert.equal(b.value.text,'Allowed');
      else assert.equal(b.value.title,'Still locked');
      return b.value;
    },
    full(ast,{title,...row}){assert.deepEqual(layout(ast.word),row)},
  }),bytes=>lockCopy(bytes,allowed,lock));
}
select('controls','D013','protected-label',s=>{
  setup(s,group);
  const edit=(n,t)=>({kind:'word.editTextSelection',paragraphId:'word:para:E000000'+n,startOffset:0,endOffset:1,text:t});
  return {archive:true,read,full,invalid:[edit(2,'A'),{kind:'word.setParagraph',paragraphId:'word:para:E0000002',runs:[{text:'A'}]},
    {kind:'word.setRunFormat',paragraphId:'word:para:E0000002',startOffset:0,endOffset:1,format:{color:'#663399'}}],
    command:edit(1,'B'),
    verify(a,b){assert.deepEqual(a.value.rows,b.value.rows);assert.equal(b.value.body[1],'B'+a.value.body[1].slice(1));return b.value.rows;}};
});

test('D013 publication accepts only bindings owned by a removed, unlocked Word control',async()=>{
  const {verifyOfficeCompilation}=await installed('document/dist/opc/ooxml/publication.js');
  const initial=fixture(readFileSync(join(source,form)));
  const s=open(form,initial);
  let saved;
  try{
    setup(s,remove(700));
    saved=s.serialize();
  }finally{s.close()}
  const replace=(bytes,part,from,to)=>{
    const entries=unzipSync(bytes);
    const value=strFromU8(entries[part]);
    assert.ok(value.includes(from),part+' '+from);
    entries[part]=strToU8(value.replace(from,to));
    return zipSync(entries);
  };
  const rejected=(before,after)=>assert.throws(()=>verifyOfficeCompilation(before,after,false),/retained package part changed/iu);
  assert.doesNotThrow(()=>verifyOfficeCompilation(initial,saved,false));
  const unchanged=unzipSync(saved);
  unchanged[main]=unzipSync(initial)[main];
  rejected(initial,zipSync(unchanged));
  const binding='<we:binding id="station" type="text" appref="700"/>';
  rejected(initial,replace(initial,linkPart,binding,''));
  rejected(initial,replace(saved,linkPart,'appref="808"','appref="701"'));
  rejected(initial,replace(saved,linkPart,'store="offline"','store="online"'));
  rejected(initial,replace(saved,'word/webextensions/taskpanes.xml','width="340"','width="310"'));
  rejected(replace(initial,linkPart,binding,binding.replace('id=', 'hint="opaque" id=')),saved);
  for(const value of ['<w15:webExtensionCreated w:val="0"/>','<w15:webExtensionCreated/><w:lock w:val="sdtLocked"/>',
    '<w15:webExtensionCreated/><w:id w:val="700"/>'])
    rejected(replace(initial,main,'<w15:webExtensionCreated/>',value),saved);
  const alias=bytes=>replace(bytes,'_rels/.rels','</Relationships>',
    '<Relationship Id="other" Type="urn:vendor" Target="'+linkPart+'"/></Relationships>');
  rejected(alias(initial),alias(saved));
  const workbook=bytes=>replace(bytes,'[Content_Types].xml','wordprocessingml.document.main','spreadsheetml.sheet.main');
  rejected(workbook(initial),workbook(saved));
});
