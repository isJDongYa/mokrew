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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {changedParts,sha256} from '../pptx-external-agent-roundtrip.mjs';
import { assertSlideCompilation, decks, session } from './support/deck.mjs';

const { build, read, output } = decks('native-font-slots');
const { createPptxDocumentSession: open } = await session();
const name = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const input = read(name);
const owner={slideId:'256',shapeId:'7'};
const roles={latin:'Georgia',eastAsian:'PingFang SC',complexScript:'Geeza Pro',symbol:'Symbol'};
const samples=[
  {text:'校准 A مرحبا Ω',fontRoles:roles},
  {text:'东亚',fontRoles:{eastAsian:'PingFang SC'}},
  {text:'العربية',fontRoles:{complexScript:'Geeza Pro'}},
  {text:'Αβ',fontRoles:{symbol:'Symbol'}},
  {text:'Latin',fontFamily:'Cambria'},
];
const story=s=>s.ast().presentation.slides[0].elements.find(v=>v.id==='7').textBody.paragraphs;
const result={tree:build,name,source:sha256(input),cases:[]};
const command=paragraphs=>({kind:'presentation.setShapeText',...owner,paragraphs});
function verify(session,expected){
  const p=story(session);
  assert.equal(p.length,samples.length);
  for(const [i,item] of p.entries()){
    const role=samples[i].fontRoles??{latin:samples[i].fontFamily};
    for(const source of [item.runs[0],item.endParagraphRunProperties])assert.deepEqual(source.fontRoles,role);
    assert.deepEqual(item.defaultRunProperties.fontRoles,{latin:'Arial',eastAsian:'Arial',complexScript:'Arial',...role});
    for(const key of Object.keys(role))if(item.defaultRunSources)assert.equal(item.defaultRunSources['fontRoles.'+key],'paragraph');
    assert.equal(item.runs[0].text,expected[i]);
  }
  return p.map(v=>v.runs[0].fontRoles);
}
function verifyXml(bytes){
  const xml=Buffer.from(unzipSync(bytes)['ppt/slides/slide1.xml']).toString();
  const shape=xml.split('<p:sp>').find(s=>s.startsWith('<p:nvSpPr><p:cNvPr id="7"'));
  const paragraphs=[...shape.split('</p:sp>')[0].matchAll(/<a:p(?:\s[^>]*)?>(.*?)<\/a:p>/gsu)];
  assert.equal(paragraphs.length,samples.length);
  for(const [i,[,paragraph]] of paragraphs.entries()){
    const expected=samples[i].fontRoles??{latin:samples[i].fontFamily};
    for(const tag of ['defRPr','rPr','endParaRPr']){
      const props=paragraph.split('<a:'+tag)[1].split('</a:'+tag+'>')[0];
      const names={latin:'latin',ea:'eastAsian',cs:'complexScript',sym:'symbol'};
      const fonts=[...props.matchAll(/<a:(latin|ea|cs|sym) typeface="([^"]*)"\/>/gu)];
      assert.equal(fonts.length,Object.keys(expected).length);
      assert.deepEqual(Object.fromEntries(fonts.map(([,type,font])=>[names[type],font])),expected);
    }
  }
}
const op=command(samples.map(({text,...style})=>({defaultRunProperties:style,endParagraphRunProperties:style,runs:[{text,...style}]})));
const expected=samples.map(o=>o.text);
for(const mode of ['full','incremental']){
  const session=open(name,input);
  let bytes;
  try{
    const original=session.ast();
    for(const fontRoles of ['Arial',[],{eastAsian:5},{symbol:null}]){
      assert.throws(()=>session.apply(command([{runs:[{text:'invalid',fontRoles}]}])),/fontRoles/u);
      assert.strictEqual(original,session.ast());
    }
    assert.equal(session.apply(op).changed,true);
    verify(session,expected);
    assert.ok(session.undo());assert.strictEqual(original,session.ast());
    assert.ok(session.redo());verify(session,expected);
    bytes=session.serialize({archiveMode:mode});
    assertSlideCompilation(session, mode, 'ppt/slides/slide1.xml');
  }finally{session.close()}
  const persisted=join(output,mode+'.pptx');
  writeFileSync(persisted,bytes);
  const reopened=open(persisted,readFileSync(persisted));
  try{
    const slots=verify(reopened,expected);
    const current=story(reopened);
    const update=current.map((v,i)=>({...v,runs:[{...v.runs[0],text:'2 '+expected[i]}]}));
    assert.equal(reopened.apply(command(update)).changed,true);
    const second=join(output,mode+'-again.pptx');
    writeFileSync(second,reopened.serialize({archiveMode:mode}));
    assertSlideCompilation(reopened, mode, 'ppt/slides/slide1.xml');
    const twice=readFileSync(second);
    verifyXml(bytes);verifyXml(twice);
    const last=open(second,twice);
    try{
      assert.deepEqual(verify(last,expected.map(v=>'2 '+v)),slots);
      for(const pair of [[input,bytes],[bytes,twice]])assert.deepEqual(changedParts(...pair),['ppt/slides/slide1.xml']);
      assert.equal(last.undo(),false);
      assert.equal(last.state().dirty,false);
      assert.equal(last.state().canRedo,false);
      result.cases.push({mode,slots,first:sha256(bytes),second:sha256(twice),invalidInputs:4});
    }finally{last.close()}
  }finally{reopened.close()}
}
assert.equal(sha256(read(name)),result.source);
writeFileSync(join(output,'font-slots.json'),JSON.stringify(result,null,2)+'\n');
console.log('PPTX native font roles, five run types, paragraph defaults and ends: two writes and cold opens per archive mode');
