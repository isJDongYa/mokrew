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
const checkFiles = documentCheck('docx', 'story-flow');
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {chain,flowXml,name,origin,revised,text} from '../docx-story-flow.mjs';

const source=readFileSync(join(checkFiles.fixtures,name));
const output=checkFiles.output,main='word/document.xml';
const originalStyles=Buffer.from(unzipSync(source)['word/styles.xml']);
const hash=value=>createHash('sha256').update(value).digest('hex');
const archive=mode=>{
  const parts=unzipSync(source);
  parts[main]=strToU8(flowXml(strFromU8(parts[main]),mode));
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
};
const write=(file,data)=>{

  writeFileSync(join(output,file),data instanceof Uint8Array?data:JSON.stringify(data,null,2)+'\n');
};
const body=s=>s.ast().word.blocks;
const boxes=s=>body(s).flatMap(b=>(b.runs??[]).flatMap(r=>r.image?.box?[r.image]:[]));
const search=(s,query)=>s.read({scope:'search',storyId:'*',query}).word.items;
const stories=s=>s.read({scope:'stories'}).word.items.filter(item=>item.id.startsWith('word:story:body:text-box:'));
const order=s=>stories(s).find(item=>item.id===chain).frames.map(f=>f.drawingId);
const issues=async s=>(await s.validateSchema()).issues.map(({part,category,xpath,detail})=>({part,category,xpath,detail}));
const link=(drawingId,targetDrawingId,unlink=false)=>({kind:'word.linkTextBoxes',drawingId,targetDrawingId,unlink});
function reject(s,command,pattern){
  const ast=s.ast(),cursor=s.state().cursor,before=s.serialize();
  assert.throws(()=>s.apply(command),pattern);
  assert.strictEqual(s.ast(),ast);
  assert.equal(s.state().cursor,cursor);
  assert.deepEqual(s.serialize(),before);
}
function commit(s,command,check){
  const previous=s.ast(),revision=s.state().cursor;
  assert.ok(s.apply(command).changed);
  const after=s.ast();
  assert.equal(s.state().cursor,revision+1);
  check(s);
  assert.ok(s.undo());assert.strictEqual(s.ast(),previous);
  assert.ok(s.redo());assert.strictEqual(s.ast(),after);
  check(s);
}

test('OB-04 rejects a self-link, a back edge and reusing an occupied continuation without side effects',()=>{
  const s=open(name,source);
  try {
    assert.deepEqual(order(s),['71','72']);
    for(const [a,b] of [['71','71'],['72','71'],['71','72']])reject(s,link(a,b),/different empty text box/u);
    assert.deepEqual(s.serialize(),source);
    const original=boxes(s)[0].box.paragraphs;
    const intact=d=>{
      assert.deepEqual(order(d),['71']);
      assert.deepEqual(boxes(d)[0].box.paragraphs,original);
      assert.equal(boxes(d)[1].box.paragraphs[0].text,'');
      assert.equal(search(d,origin).length,1);
    };
    commit(s,link('71','72',true),intact);
    const bytes=s.save(),cold=open(name,bytes);
    try{intact(cold);write('detached.docx',bytes)}finally{cold.close()}
  }finally{s.close()}
});

for(const mode of ['gap','zero','missing','orphan','heads','duplicate']){
  test('OB-04 preserves unrelated text and does not silently repair the chain · '+mode,()=>{
    const bytes=archive(mode),s=open(name,bytes);
    const markup=d=>strFromU8(d.readPart(main)).match(/<wps:(?:txbx|linkedTxbx)\b[^>]*>/gu);
    const links=markup(s);
    try{
      const expected=mode==='orphan'?['71']:mode==='heads'?['71','73','72']:
        mode==='duplicate'?['71','72','73']:['71','72'];
      const check=d=>{
        assert.deepEqual(order(d),expected);
        assert.deepEqual(markup(d),links);
        const [first,second]=boxes(d);
        assert.equal(first.box.paragraphs[0].text,origin);
        assert.deepEqual(second.box.paragraphs,[]);
        if(['zero','missing'].includes(mode))assert.equal(second.box.invalidLink,true);
        assert.deepEqual(search(d,origin).map(hit=>hit.storyId),[chain]);
        const hit=search(d,'Watcher');
        assert.equal(hit.length,mode==='duplicate'?0:1);
        if(mode==='heads')assert.match(hit[0].paragraphId,/:frame:73$/u);
        if(mode==='orphan')assert.ok(stories(d).some(item=>item.id.endsWith(':8')&&item.frames[0].drawingId==='72'));
      };
      check(s);
      reject(s,link('71','72',true),mode==='heads'?/identifier is ambiguous/u:
        mode==='orphan'?/Select a continuation/u:/顺序重复或中断/u);
      assert.deepEqual(s.serialize(),bytes);
      const id=body(s).find(p=>p.type==='paragraph'&&p.text).id;
      commit(s,{kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,text:'Verified '},check);
      const saved=s.save(),cold=open(name,saved);
      try{
        check(cold);
        assert.match(body(cold).find(p=>p.id===id).text,/^Verified /u);
        write(mode+'.docx',saved);write(mode+'.json',{source:hash(bytes),saved:hash(saved),links,stories:stories(cold)});
      }finally{cold.close()}
    }finally{s.close()}
  });
}

for(const mode of ['bidi','ltr'])test('LY-06 logical digit replacement is independent of visual column order · '+mode,async()=>{
  const original=open(name,source),bytes=archive(mode),s=open(name,bytes);
  const diagnostics=await issues(original);
  original.close();
  try{
    assert.deepEqual(await issues(s),diagnostics);
    const check=(d,expected)=>{
      assert.deepEqual(order(d),['71','72']);
      const table=body(d).find(b=>b.type==='table');
      assert.equal(table.bidiVisual,mode==='bidi');
      const [rtl,ltr]=table.rows[0].cells.map(cell=>cell.blocks[0]);
      assert.equal(ltr.text,'Control');assert.equal(ltr.paragraphFormat.bidi,false);
      const box=boxes(d)[0].box.paragraphs[0];
      for(const p of [box,rtl]){
        assert.equal(p.text,expected);assert.equal(p.paragraphFormat.bidi,true);
        const flags=p.runs.flatMap(r=>Array.from(r.text,()=>r.rightToLeft));
        assert.deepEqual(flags,Array.from(expected,c=>!/[0-9]/u.test(c)));
      }
      assert.deepEqual(search(d,expected).map(hit=>hit.storyId).sort(),['word:story:body',chain]);
      assert.equal(boxes(d)[2].box.direction,'vert270');
      return rtl.id;
    };
    const id=check(s,text),startOffset=text.indexOf('2');
    const edit={startOffset,endOffset:startOffset+1,text:'8'};
    commit(s,{kind:'document.batch',commands:[
      {kind:'word.editTextBoxParagraph',drawingId:'71',paragraphIndex:0,...edit},
      {kind:'word.editTextSelection',paragraphId:id,...edit},
    ]},d=>check(d,revised));
    const saved=s.save(),cold=open(name,saved);
    try{
      check(cold,revised);
      assert.deepEqual(await issues(cold),diagnostics);
      assert.deepEqual(cold.readPart('word/styles.xml'),originalStyles);
      write(mode+'.docx',saved);
      write(mode+'.json',{fixture:hash(source),input:hash(bytes),saved:hash(saved),diagnostics,stories:stories(cold)});
    }finally{cold.close()}
  }finally{s.close()}
});
