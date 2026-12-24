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
// Use the package and field projections independently. A cached field value
// belongs to the main story, not to the custom property part.
import assert from 'node:assert/strict';
import {clean,select,setup,open,xmlPart} from './docx-session-command.mjs';
const key='typed-properties',part='docProps/custom.xml';
const custom=(name,valueType,value)=>({kind:'word.setCustomProperty',name,valueType,value});
const code='DOCPROPERTY "Survey score" \\# "000"';
const refresh={kind:'word.refreshFields',report:true,locale:'zh-CN'};
const typed=[
  ['station','Station','lpwstr','009','009'],
  ['date','Gate due','filetime','2026-12-08T20:00:00+08:00','2026-12-08T12:00:00.000Z'],
  ['score','Survey score','i4',9,9],
];
const read=async({w,ui,query})=>{
  const fields=(await query('fields')).items.filter(f=>f.instruction===code);
  const native=word=>word.fields.filter(f=>f.instruction===code).map(f=>[f.result,f.documentProperty]);
  const visible=fields.map(f=>[f.result,f.documentProperty]);
  assert.deepEqual(visible,native(w));assert.deepEqual(visible,native(ui));
  for(const f of fields){
    const detail=(await query('fields',{id:f.id})).field;
    assert.deepEqual(detail.documentProperty,f.documentProperty);
    assert.equal(detail.hasCachedResult,true);
  }
  const manifest=(await query('package',{limit:100})).items;
  const rows=[];
  if(manifest.some(p=>p.path===part)){
    const projection=(await query('package',{id:part})).part.propertyValues;
    assert.equal(projection.kind,'custom');
    for(const [index,item] of projection.items.entries()){
      if(item.name!=='property')continue;
      const child=projection.items[index+1];assert.ok(child.path.startsWith(item.path+'/'));
      rows.push([item.attributes.name,child.name,child.text]);
    }
  }
  return {rows,visible};
};
const view=ast=>ast.container.properties.custom.map(({name,valueType,value})=>[name,valueType,value]);
const bad=custom('Invalid date','filetime','2026-02-30T00:00:00Z');
for(const [label,name,type,input,value] of typed){
  select(key,'D086',label,(s,w)=>{
    setup(s,{kind:'word.insertField',paragraphId:w.blocks[0].id,offset:0,instruction:code,result:'007'});
    return {archive:true,command:custom(name,type,input),read,invalid:[bad],
      parts:[part,'[Content_Types].xml','_rels/.rels'],
      verify(a,b){
        assert.deepEqual(a.value.rows,[]);
        assert.deepEqual(b.value.rows,[[name,type,String(value)]]);
        assert.deepEqual(view(b.ast),[[name,type,value]]);
        const from=a.value.visible[0],to=b.value.visible[0];
        assert.equal(from[0],'007');assert.equal(from[1].available,false);
        assert.equal(to[0],'007');assert.equal(to[1].available,label==='score');
        if(label==='score')assert.equal(to[1].valueType,'i4');
        return {name,type,value,binding:to[1]};
      },
      full(ast){assert.deepEqual(view(ast),[[name,type,value]])},
      inspect(bytes){
        const probe=open('test.docx',bytes);
        try{
          const receipt=probe.apply(refresh);
          assert.equal(probe.ast().word.fields[0].result,label==='score'?'009':'007');
          assert.equal(receipt.changed,label==='score');
          return {displayAfterRefresh:probe.ast().word.fields[0].result};
        }finally{probe.close()}
      }};
  });
}
select(key,'D086','removed',(s,w)=>{
  for(const [,name,type,input] of typed)setup(s,custom(name,type,input));
  setup(s,{kind:'word.insertField',paragraphId:w.blocks[0].id,offset:0,instruction:code,result:'007'});
  setup(s,refresh);
  return {archive:true,command:{kind:'word.setCustomProperty',name:'Survey score',remove:true},invalid:[bad],parts:[part],read,
    verify(a,b){
      assert.equal(a.value.visible[0][1].available,true);
      assert.deepEqual(b.value.rows,a.value.rows.slice(0,2));
      assert.deepEqual(view(b.ast),view(a.ast).slice(0,2));
      const field=b.value.visible[0];
      assert.equal(field[0],'009');
      assert.deepEqual(field[1],{name:'Survey score',source:'missing',available:false});
      return {properties:b.value.rows,result:field[0],source:field[1]};
    },
    full(ast){assert.equal(view(ast).length,2);assert.equal(ast.word.fields[0].documentProperty.available,false)},
    inspect(bytes,before){
      const probe=open('test.docx',bytes);
      try{
        const prior=probe.ast();
        const report=probe.apply(refresh);
        assert.equal(report.changed,false);assert.equal(probe.ast(),prior);
        assert.equal(report.diagnostics[0].reason,'field-unsupported-or-unresolved');
        assert.match(report.diagnostics[0].message,/找不到文档属性，已保留原域结果/);
        assert.equal(probe.ast().word.fields[0].result,'009');
        assert.equal(xmlPart(bytes,'word/document.xml'),xmlPart(before,'word/document.xml'));
        return clean(report.diagnostics);
      }finally{probe.close()}
    }};
});
