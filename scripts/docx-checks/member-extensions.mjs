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
import {select,clean,open,source} from '../docx-session-command.mjs';
import {book,memberCopy,records,compareMembers} from '../docx-member-extensions.mjs';
const request=removeDrawingExtension=>({kind:'word.setImageProperties',drawingId:'109',removeDrawingExtension});
for(const record of records){
  select('member-extensions','D109',record.kind,()=>{
    const command=request(record);
    return {
      command,archive:true,
      invalid:[request({...record,memberId:'112'}),request({...record,value:'changed'}),request({...record,uri:'urn:unrelated'}),
        {...command,drawingId:'1'},{...command,width:50}],
      async read({w,ui,query}){
        const group=await query('drawings',{id:'109'});
        const extensions=word=>word.blocks.find(block=>block.drawingId==='109').drawingExtensions;
        assert.deepEqual(group.item.drawingExtensions,clean(extensions(w)));
        assert.deepEqual(clean(extensions(ui)),clean(extensions(w)));
        const ink=await query('drawings',{id:'70'}),pic=await query('drawings',{id:'1'});
        return {properties:extensions(w),image:pic.item.resourceId,ink:ink.item.ink.partPath};
      },
      verify({value:a},{value:b}){
        assert.deepEqual(a.properties.filter(p=>p.memberId),records);
        assert.deepEqual(b,{...a,properties:a.properties.filter(p=>p.kind!==record.kind)});
        return {removed:record,before:a,after:b};
      },
      inspect(bytes,input){return compareMembers(bytes,input,[record.kind])},
    };
  },memberCopy);
}

test('Foreign, ambiguous, locked or malformed shape extensions cannot be removed',()=>{
  const bytes=readFileSync(join(source,book[0]));
  const invalid=[
    [0,xml=>xml.replace('classificationOutcomeType="watermark"','classificationOutcomeType="other"')],
    [0,xml=>xml.replace('<a:cNvSpPr/>','<a:cNvSpPr><a:spLocks noSelect="1"/></a:cNvSpPr>')],
    [1,xml=>xml.replace('<sk:seed>394','<sk:seed>4294967296')],
    [1,xml=>xml.replace('<sk:lineSketchCurved/>','<sk:lineSketchCurved/><sk:lineSketchScribble/>')],
    [1,xml=>xml.replace('<sk:seed>394</sk:seed>','<sk:other/>')],
    [2,xml=>xml.replace('val="tx"','val="link"')],
    [2,xml=>xml.replace('xmlns:color="'+records[2].uri+'"','xmlns:color="urn:foreign"')],
    [2,xml=>xml.replace(/<a:r><a:rPr><a:hlinkClick .+?Gauge details<\/a:t><\/a:r>/u,'$&$&')],
  ];
  for(const [index,modify] of invalid){
    const input=memberCopy(bytes,modify),s=open(book[0],input);
    try{
      const ast=s.ast(),record=records[index];
      assert.ok(!s.read({scope:'drawings',id:'109'}).word.item.drawingExtensions.some(item=>item.kind===record.kind));
      assert.throws(()=>s.apply(request(record)));
      assert.equal(s.ast(),ast);assert.equal(s.state().format,'docx');
    }finally{s.close()}
  }
});
