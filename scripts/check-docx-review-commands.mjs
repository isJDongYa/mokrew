// D092. Only the derived input has two identically named categories.
import assert from 'node:assert/strict';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {kind,select,xmlPart} from './docx-session-command.mjs';
const glossary='word/glossary/document.xml',main='word/document.xml';
function sameName(bytes){
  const parts=unzipSync(bytes),xml=strFromU8(parts[glossary]);
  const changed=xml.replace('Inspect central landing','Inspect lower platform')
    .replace(/(<w:docPartPr><w:name w:val="Inspect lower platform"\/><w:style w:val="Heading1"\/><w:category><w:name w:val=")Inspection instructions/u,'$1North')
    .replace('Inspection instructions','South')
    .replace('<w:t>Check the central landing.</w:t>', '<w:rPr><w:b/><w:color w:val="234599"/></w:rPr><w:t xml:space="preserve">Check the </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>central landing.</w:t>');
  assert.notEqual(changed,xml);parts[glossary]=strToU8(changed);
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}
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
