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
// D092. Only the derived input has two identically named categories.
import assert from 'node:assert/strict';
import {sameName,formFields,customMergeFields} from '../docx-interactive-field-cases.mjs';
import {kind,select,xmlPart} from '../docx-session-command.mjs';
const glossary='word/glossary/document.xml',main='word/document.xml';
const compact=fields=>fields.map(({instruction,result})=>[instruction,result]);
const read=async({query,w,ui})=>{
  const items=(await query('fields')).items;
  assert.deepEqual(compact(items),compact(w.fields));
  assert.deepEqual(compact(ui.fields),compact(w.fields));
  for (const item of items){
    const actual=(await query('fields',{id:item.id})).field;
    assert.equal(actual.result,item.result);assert.equal(actual.instruction,item.instruction);
    const f=w.fields.find(f=>f.id===item.id);
    if(f.interactive?.kind==='autoTextList'){
      assert.deepEqual(actual.interactive.options.items,f.interactive.options);
      const second=(await query('fields',{id:item.id,offset:1,limit:1})).field.interactive.options;
      assert.equal(second.total,2);assert.deepEqual(second.items,[f.interactive.options[1]]);
    }else if(f.interactive?.prompt)assert.equal(actual.interactive.prompt,f.interactive.prompt);
  }
  return items;
};
for (const [i,category] of ['North','South'].entries())select('WC-112','D092','entry-'+category,(s,w)=>{
  const options=w.glossary.slice(0,2);
  assert.deepEqual(options.map(e=>e.category),['North','South']);
  assert.equal(options[0].name,options[1].name);
  const f=w.fields.find(a=>a.instruction.startsWith('AUTOTEXTLIST ')),entry=options[i];
  const choose=entryId=>kind('selectAutoTextFieldEntry',{fieldId:f.id,entryId});
  return {read,command:choose(entry.id),invalid:[choose('missing'),choose(w.glossary[2].id)],
    verify(a,b){
      const item=b.w.fields.find(field=>field.id===f.id);
      assert.equal(item.instruction,f.instruction);
      assert.equal(item.result,entry.blocks[0].text);
      const runs=b.w.blocks.find(p=>p.id===f.paragraphId).runs;
      const span=runs.findIndex(r=>r.text==='Check the ');
      if(i){
        assert.notEqual(span,-1);
        assert.equal(runs[span].bold,true);assert.equal(runs[span].color,'#234599');
        assert.equal(runs[span+1].italic,true);
      }
      return {id:entry.id,category,result:item.result,name:entry.name,runs:runs.map(r=>[r.text,r.directFormat])};
    },
    inspect(bytes,before){
      assert.equal(xmlPart(bytes,glossary),xmlPart(before,glossary));
      const xml=xmlPart(bytes,main);assert.ok(xml.includes(i?'central landing.':'lower access platform.'));
      return {selected:category,glossaryUnchanged:true};
    }};
},sameName);
for (const [op,answer] of [['ASK','Week 41'],['FILLIN','Station 27']])select('WC-113','D092','answer-'+op,(s,w)=>{
  const f=w.fields.find(a=>a.instruction.startsWith(op+' '));
  const apply=(answer,fieldId=f.id)=>kind('answerFieldPrompt',{fieldId,answer});
  return {read,command:apply(answer),invalid:[apply('\u0001'),apply(answer,w.fields[1].id),apply(answer,'missing')],
    verify(a,b){
      const actual=compact(b.w.fields),expected=compact(a.w.fields);
      if(op==='ASK'){
        for(const index of [0,1,2])expected[index][1]=answer;
        assert.ok(b.w.bookmarks.some(m=>m.name==='RoutingPeriod'&&m.startParagraphId===f.paragraphId));
      }else expected[4][1]=answer;
      assert.deepEqual(actual,expected);
      return actual;
    }};
});

for(const [index,value] of ['☐','North','187'].entries()){
  const key='WF-0'+(20+index);
  select(key,'D092','protected-form',(s,w)=>{
    const write=(i,value)=>kind('fillLegacyFormField',{fieldId:w.fields[i].id,value});
    const command=write(index,value);
    return {
      command,
      invalid:[write(3,'☐'),write(4,'44'),write(5,'77'),write(2,'1234'),write(2,'abc'),write(1,'South'),
        {...command,locked:false},{...command,instruction:'TIME'},kind('updateField',{fieldId:command.fieldId,result:value})],
      async read(ctx) {
        const items=await read(ctx);
        const forms=[];
        for(const f of ctx.w.fields.slice(0,5)) {
          const {legacyForm}= (await ctx.query('fields',{id:f.id})).field;
          assert.equal(legacyForm.type,f.legacyForm.type);
          if(legacyForm.type==='dropdown')assert.deepEqual(legacyForm.options.items,f.legacyForm.options);
          forms.push(legacyForm);
        }
        return {items,forms};
      },
      verify(a,b){
        const expected=compact(a.w.fields);
        expected[index][1]=value;
        assert.deepEqual(compact(b.w.fields),expected);
        const result=b.w.fields[index].legacyForm;
        if(index===0)assert.equal(result.checked,false);
        if(index===1)assert.equal(result.selectedIndex,0);
        assert.equal(b.w.settings.documentProtection.edit,'forms');
        return {form:result,expected};
      },
    };
  },bytes=>formFields(bytes,'forms'));
}

for(const alias of [true,false])select(alias?'UI-S006':'UI-T315','D092',alias?'column-alias':'greeting',(s)=>{
  const src='站名,Address 1,Address 2,City,Postal Code\r\n东港站,环路一号,,上海,200000\r\n北湾站,港路二号,四楼,厦门,361000';
  s.apply(kind('setMailMergeSource',{sourceName:'stations.csv',dataBase64:Buffer.from(src).toString('base64')}));
  const word=s.ast().word;
  const map=mappings=>kind('setMailMergeMappings',{mappings:{...word.mailMergeSource.mappings,...mappings}});
  const greet=(fallback,i=3)=>kind('setGreetingFallback',{fieldId:word.fields[i].id,fallback});
  const readFields=async({query,w,ui})=>{
    const items=(await query('fields')).items;
    assert.deepEqual(items.map(f=>f.mergeField),w.fields.map(f=>f.mergeField));
    assert.deepEqual(ui.fields.map(f=>f.mergeField),w.fields.map(f=>f.mergeField));
    for(const {id,mergeField} of items)assert.deepEqual((await query('fields',{id})).field.mergeField,mergeField);
    return items.map(f=>[f.id,f.instruction,f.mergeField]);
  };
  return {
    read:readFields,command:alias?map({'站点':'站名'}):greet('各位同事，'),
    invalid:alias?[map({'站点':'不存在'}),{...map({UnknownRole:'站名'}),mergeAliases:['UnknownRole']}]
      :[greet('invalid\u0001'),greet('Unrelated',0),greet('Locked',4)],
    parts:[alias?'word/settings.xml':main],
    verify(a,b){
      if(alias){
        assert.ok(a.w.fields.slice(0,3).every(f=>f.mergeField.unmatched));
        assert.deepEqual(b.w.fields.slice(0,3).map(f=>f.mergeField.sourceColumn),['站名','站名',undefined]);
        assert.equal(b.w.fields[2].mergeField.unmatched,true);
        assert.deepEqual(compact(a.w.fields),compact(b.w.fields));
        assert.equal(b.w.mailMergeSource.mappings['站点'],'站名');
      }else{
        assert.equal(b.w.fields[3].mergeField.fallback,'各位同事，');
        assert.match(b.w.fields[3].instruction,/\\l "2052"/u);
        assert.equal(b.w.fields[4].result,'Locked');
      }
      return b.value;
    },
    inspect(bytes){
      const xml=xmlPart(bytes,alias?'word/settings.xml':main);
      assert.ok(xml.includes(alias?'w:mappedName w:val="站点"':'各位同事，'));
      return {alias};
    }
  };
},customMergeFields);

const sources=[{tag:'Chen19',pages:'14'},{tag:'Board24',pages:'28–32'}];
const store='customXml/item1.xml';
const sourceRead=async({query,w,ui})=>{
  const actual=await read({query,w,ui});
  const missing=w.fields.find(f=>f.bibliographyTags?.includes('Missing01'));
  assert.equal(missing.result,'Reference preserved offline');
  const deps=(await query('fields',{id:missing.id})).dependencies;
  assert.equal(deps.problem,'field-bibliography-source-missing');
  assert.deepEqual(deps.sources,[{type:'bibliography',key:'Missing01'}]);
  return {fields:compact(actual),missing:deps.problem};
};
for(const citation of [true,false])select(citation?'WC-126':'WC-125','D072',citation?'multiple-pages':'sorted-sources',(s,w)=>{
  const target=w.blocks.find(p=>p.text?.startsWith(citation?'Method follow-up:':'Additional listing:'));
  const insert=spec=>kind(citation?'insertCitation':'insertBibliography',{paragraphId:target.id,offset:target.text.length,...spec});
  const command=insert(citation?{sources:[...sources,sources[0]]}:{sourceTags:['Board24','Chen19','Board24']});
  const invalid=(citation?[{sources:[]},{sources:[...sources,{tag:'Chen19',pages:'33'}]}, {sources:[{tag:'Chen19',pages:'1\n2'}]},
    {sources,sourceTag:'Board24'},{sources:[{tag:'Missing01'}]}]:[{sourceTags:[]},{sourceTags:['Missing01']},{sourceTags:['']}]).map(insert);
  return {command,invalid,read:sourceRead,archive:true,verify(a,b){
    assert.deepEqual(a.w.bibliography.sources,b.w.bibliography.sources);
    const f=b.w.fields.find(f=>f.paragraphId===target.id);
    assert.equal(f.instruction,citation?'CITATION "Chen19" \\p "14" \\m "Board24" \\p "28–32"':'BIBLIOGRAPHY \\m "Board24" \\m "Chen19"');
    assert.deepEqual(f.bibliographyTags,citation?['Chen19','Board24']:['Board24','Chen19']);
    if(citation)assert.equal(f.result,'(Chen, 2019, p. 14; River Survey Board, 2024, pp. 28–32)');
    else{
      const lines=f.result.split('\n');
      assert.equal(lines.length,2);assert.match(lines[0],/^Chen, A\. \(2019\)/u);assert.match(lines[1],/^River Survey Board\. \(2024\)/u);
    }
    return {instruction:f.instruction,result:f.result,problem:b.value.missing};
  }};
});
for(const author of [true,false])select(author?'WC-127':'WC-129','D072',author?'author':'style',(s,w)=>{
  const update=sourceTag=>kind('updateBibliographySource',{sourceTag,property:'author',value:'Zhao'});
  const style=style=>kind('setBibliographyStyle',{style});
  return {command:author?update('Chen19'):style('MLA'),invalid:[author?update('Missing01'):style('invalid')],
    read:sourceRead,archive:true,parts:[main,store],verify(a,b){
      if(!author)assert.deepEqual(a.w.bibliography.sources,b.w.bibliography.sources);
      else assert.equal(b.w.bibliography.sources.find(item=>item.tag==='Chen19').authors[0].last,'Zhao');
      const results=b.w.fields.map(f=>f.result);
      assert.equal(results[0],author?'(Zhao, 2019)':'(Chen)');
      assert.match(results[2],author?/Zhao, 2019, p\. 14/u:/Chen 14/u);
      assert.deepEqual(results.slice(3,5),['Editorial archive citation','Reference preserved offline']);
      assert.match(results[5],author?/Zhao, A\./u:/Chen, Ada\./u);
      return {style:b.w.bibliography.style,results,missing:b.value.missing};
    }};
});
