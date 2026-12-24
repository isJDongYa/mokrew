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
import { test } from 'node:test';
import { installed } from '../scripts/document-check.mjs';

const { sheetFormNumbers } = await installed('growth.document.xlsx/dist/ui/sheet-form-number.js');

function fixture() {
  const edits=sheetFormNumbers();
  const doc={body:{},querySelector:()=>null};
  const input=()=>({
    type:'number',isConnected:true,ownerDocument:doc,closest:()=>null,
    focus(){doc.activeElement=this},
  });
  const writes=[];
  const target={input:input(),pane:'topLeft',sheet:'one',drawing:'drawing',control:'1030',value:8,revision:1,
    async write(value){writes.push(value)}};
  doc.activeElement=target.input;
  function remount(value,change={}){
    const previous=target.input;
    edits.reset(change.editable!==false);
    previous.isConnected=false;
    doc.activeElement=doc.body;
    Object.assign(target,{input:input(),value,revision:target.revision+1},change);
    if(!change.deleted)edits.register({...target},()=>{});
    if(change.moved)doc.activeElement={};
    edits.mounted();
  }
  return {doc,edits,target,remount,writes};
}
const step=value=>Math.min(14,value+2);

test('deferred arrows use each confirmed revision and stop at the endpoint',async()=>{
  const {doc,edits,target,remount,writes}=fixture();
  target.write=async value=>{
    writes.push(value);await Promise.resolve();
    remount(value);
  };
  const owner={...target};
  await Promise.all([step,step,step,step].map(change=>edits.apply(owner,change)));
  assert.deepEqual(writes,[10,12,14]);
  assert.equal(doc.activeElement,target.input);
});

test('a rejected form command cannot replay the rest of the queue',async()=>{
  const {edits,target,writes}=fixture();
  target.write=async value=>{writes.push(value);throw Error('protected')};
  await assert.rejects(Promise.all([step,step,step].map(change=>edits.apply(target,change))),/protected/);
  assert.deepEqual(writes,[10]);
});

test('only the same active number input may reclaim focus after an acknowledged step',async()=>{
  for(const reason of ['outside','popup','object-selection','placement','disabled','moved','readonly','deleted','sheet','pane','control','drawing','revision','value','kind']){
    const {doc,edits,target,remount,writes}=fixture();
    target.write=async value=>{
      writes.push(value);await Promise.resolve();
      if(reason==='outside')doc.activeElement={};
      if(reason==='popup')doc.querySelector=()=>({});
      if(reason==='object-selection'||reason==='placement'){
        target.input.closest=selector=>selector.includes(reason==='placement'?'.is-placing-shape':'[data-object-marquee]')?{}:null;
      }
      const changes={moved:{moved:true},readonly:{editable:false},deleted:{deleted:true},sheet:{sheet:'two'},
        pane:{pane:'bottomLeft'},control:{control:'1031'},drawing:{drawing:'other'},revision:{revision:3},value:{value:9},
        disabled:{input:{...target.input,disabled:true}},kind:{input:{...target.input,type:'range'}}};
      remount(value,changes[reason]);
    };
    const owner={...target};
    await Promise.all([step,step].map(change=>edits.apply(owner,change)));
    assert.deepEqual(writes,[10],reason);
    assert.notEqual(doc.activeElement,target.input,reason);
  }
});
