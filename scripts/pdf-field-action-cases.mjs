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

const capture=async query=>({fields:(await query('fields')).items});
const field=(s,name)=>s.fields.find(f=>f.name===name);
const fill=(fieldName,value)=>({operation:'setFormFieldValue',fieldName,value});
const copy=(s,name)=>{
  const source=field(s,'intake.reference');
  return {operation:'duplicateFormField',pageNumber:source.widgets[0].pageNumber,fieldId:source.id,widgetId:source.widgets[0].id,name,x:55,y:280};
};
const calculate=(s,name,operation,names)=>({operation:'setFormAction',fieldId:field(s,name).id,
  action:'calculate',rule:{operation,names}});
const product=s=>calculate(s,'cachedTotal','PRD',['quantity','rate']);
export const cases=[
  {id:'KM2-033',file:16,capture,edit:b=>copy(b,'independent'),
    reject:b=>[[copy(b,'intake'),/名称|field|name/u]],
    verify(a,b){
      assert.equal(a.fields.length,b.fields.length+1);
      const clone=field(a,'independent');
      const source=field(a,'intake.reference');
      assert.equal(clone.value,source.value);
      assert.notEqual(clone.widgets[0].id,source.widgets[0].id);
      assert.deepEqual(clone.widgets[0].rect,[55,280,306,311]);
    },followup:()=>fill('independent','T-218'),
    verifyFollowup(a){
      assert.equal(field(a,'independent').value,'T-218');
      assert.equal(field(a,'intake.reference').value,'RUN-418');
      assert.equal(field(a,'intake.route').value,'N-2');
    }},
  {id:'KM2-038',file:73,capture,edit:product,
    reject:b=>[[calculate(b,'quantity','AVG',['absent']),/依赖/],
      [calculate(b,'quantity','SUM',['quantity']),/循环/],
      [{operation:'batch',edits:[product(b),calculate(b,'quantity','SUM',['rate','cachedTotal'])]},/循环/],
      [calculate(b,'cachedTotal','unrecognized',['rate']),/计算规则/]],
    verify(a,b){
      const result=field(a,'cachedTotal').calculation;
      assert.equal(result.status,'local');
      assert.deepEqual(result.rule,{operation:'PRD',names:['quantity','rate']});
      assert.equal(result.order,0);
      assert.deepEqual(field(a,'quantity'),field(b,'quantity'));
      assert.deepEqual(field(a,'rate'),field(b,'rate'));
    },followup:()=>fill('quantity','4'),
    verifyFollowup(a){
      assert.equal(field(a,'quantity').value,'4');
      assert.equal(field(a,'rate').value,'7.25');
      assert.equal(field(a,'cachedTotal').value,'29');
    }},
];
