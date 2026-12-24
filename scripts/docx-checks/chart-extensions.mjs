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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {select,open,clean,source} from '../docx-session-command.mjs';
import {book,layer,chart,overlay} from '../docx-chart-table.mjs';
import {remove,checkMembers,chartExtensionCopy,verifyChartInk} from '../docx-chart-extensions.mjs';

select('chart-annotations','D069','ink',()=>{
  const wrong=partial=>({...remove,userShape:{...remove.userShape,...partial}});
  return {
    command:remove,parts:[layer],archive:true,
    invalid:[wrong({id:'45'}),wrong({expectedName:'Old'}),wrong({name:'Combined'}),wrong({removeContent:null}),
      ...['id','name','relationshipId'].map(key=>wrong({removeContent:{...remove.userShape.removeContent,[key]:'stale'}}))],
    async read({w,ui,query}){
      const value=clean(overlay(chart(w)));
      assert.deepEqual(value,clean(overlay(chart(ui))));
      assert.deepEqual(value,overlay((await query('charts',{id:'11'})).chart));
      return value;
    },
    verify(a,b){
      checkMembers(a.value);checkMembers(b.value,true);
      const expected=structuredClone(a.value);
      delete expected[3].contentParts;expected[3].childCount--;
      assert.deepEqual(b.value,expected);
      return {equations:b.value[2].equations,removed:a.value[3].contentParts};
    },
    inspect:verifyChartInk,
  };
},chartExtensionCopy);

const input=readFileSync(join(source,book[0]));
test('D069 chart keeps the math alternate, inactive branch and all relationships across a content deletion',async()=>{
  const bytes=chartExtensionCopy(input),s=open(book[0],bytes);
  const schema=async session=>{
    const result=await session.validateSchema(undefined,layer);
    assert.equal(result.checkedParts,1);assert.equal(result.issueCount,0);
  };
  try{
    await schema(s);
    checkMembers(overlay(chart(s.ast().word)));
    assert.deepEqual(s.apply(remove).changedParts,[layer]);
    assert.throws(()=>s.apply(remove));
    const next=s.save();verifyChartInk(next,bytes);
    const cold=open(book[0],next);
    try{
      checkMembers(overlay(chart(cold.ast().word)),true);
      await schema(cold);
    }finally{cold.close()}
    assert.equal(s.state().format,'docx');
  }finally{s.close()}
});
test('D069 cannot remove foreign, locked, malformed or missing chart ink',()=>{
  for(const [key,needle,replacement] of [
    ['xml','noSelect="0"','noSelect="1"'],
    ['xml','<cdr:cNvGrpSpPr/>','<cdr:cNvGrpSpPr><a:grpSpLocks noSelect="1"/></cdr:cNvGrpSpPr>'],
    ['xml','bwMode="gray"','bwMode="unknown"'],
    ['xml','cdr14:contentPart r:id','cdr14:contentPart id'],
    ['xml','<a:ext cx="2286000"','<a:ext cx="-1"'],
    ['xml','<m:t>27</m:t>','<m:t>27</m:t><w:br xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'],
    ['xml','<m:f>','<m:mcJc/><m:f>'],
    ['xml','<m:oMath>','<m:oMath/><m:oMath>'],
    ['relationships','/relationships/customXml','/relationships/image'],
    ['relationships','Id="annotations"','Id="other"'],
    ['relationships','Target="../../customXml/inspection-ink.xml"','TargetMode="External" Target="urn:unavailable"'],
    ['manifest','application/inkml+xml','application/xml'],
    ['ink','http://www.w3.org/2003/InkML','urn:foreign'],
  ]){
    const bytes=chartExtensionCopy(input,parts=>{
      assert.ok(parts[key].includes(needle));
      parts[key]=parts[key].replace(needle,replacement);
    });
    const session=open(book[0],bytes);
    try{
      const ast=session.ast();
      assert.throws(()=>session.apply(remove),needle);
      assert.equal(session.ast(),ast);assert.equal(session.state().format,'docx');
    }finally{session.close()}
  }
});
test('D069 unknown Choice requests use the other shape without visiting its inactive math',()=>{
  const bytes=chartExtensionCopy(input,parts=>{
    parts.xml=parts.xml.replace('Requires="a14"','xmlns:alternate="urn:other" Requires="alternate"');
  });
  const session=open(book[0],bytes);
  try {
    const values=overlay(chart(session.ast().word));
    assert.equal(values[2].name,'Unselected');assert.equal(values[2].equations,undefined);
    session.apply(remove);verifyChartInk(session.save(),bytes);
  }finally{session.close()}
});
