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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {strFromU8} from 'fflate';
import {open,sha} from './check-docx-story-paper-desktop.mjs';
const { parseOoxmlXml,findOoxmlElements } = await installed('document/dist/opc/ooxml/xmlAst.js');

export const archived=['docx-70-archived-gate-markings.docx'];
export const vendor=['docx-98-wps-vendor-text-box.docx'];
const documentPart='word/document.xml';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
function protectedParts(t,{a,b,changed}){
  assert.deepEqual(changed.filter(part=>!part.endsWith('/')),[documentPart]);
  const original=Object.entries(a).filter(([name])=>!name.endsWith('/')&&name!==documentPart);
  const snapshots=Object.fromEntries(original.map(([path,bytes])=>[path,sha(bytes)]));
  for(const [path,digest]of Object.entries(snapshots))assert.equal(sha(b[path]),digest,path);
  const branches=zip=>{
    const tree=parseOoxmlXml(strFromU8(zip[documentPart]));
    const collect=(ns,tag)=>findOoxmlElements(tree,ns,tag).map(node=>sha(JSON.stringify(node)));
    return {alternate:collect(mc,'AlternateContent'),ole:collect(w,'object')};
  };
  const before=branches(a);
  assert.ok(before.alternate.length);assert.deepEqual(branches(b),before);
  t.log('unchanged parts and object trees',{snapshots,...before});
}
async function story(c,fixture,key,prefix){
  const t=await open(c,fixture,key);
  const read=async label=>{
    const {items}=await t.test.read({scope:'drawings'});
    const drawings=await Promise.all(items.map(async item=>(await t.test.read({scope:'drawings',id:item.id})).item));
    const intro=(await t.test.read({scope:'body',limit:2})).items[1];
    const text=(await t.test.read({scope:'paragraph',id:intro.id})).text;
    const records=drawings.map(({id,objectKind,paragraphId,access,placement,relationshipId,resourceId,previewResourceId,
      objectResourceId,anchor,text})=>({id,objectKind,paragraphId,access,placement,relationshipId,resourceId,
      previewResourceId,objectResourceId,anchor,text}));
    t.log(label,{records,intro:text});
    return {records,id:intro.id,text};
  };
  const before=await read('before');
  const expected={...before,text:prefix+before.text};
  await c.shot(key+'-source');
  await t.edit(async()=>{
    await t.d.clickGlyph('.document-body p[data-paragraph="'+before.id+'"]',0);
    await t.d.typing(prefix);
  });
  assert.deepEqual(await read('paper input'),expected);
  await t.round(async(stage,n)=>assert.deepEqual(await read(stage),n?expected:before));
  return {t,read,expected};
}

export async function vendorPreserve(c){
  const {t,read,expected}=await story(c,vendor[0],'vendor-preserve','Box B. ');
  const witness='WPS TEXT BOX EXTENSION WITNESS';
  assert.equal(expected.records.length,1);
  assert.equal(expected.records[0].objectKind,'text-box');
  const saved=await t.save();protectedParts(t,saved);
  assert.deepEqual(await read('cold'),expected);
  const selector='.document-body .office-page .word-text-box-story';
  await c.until(()=>c.evaluate('document.querySelector('+JSON.stringify(selector)+')?.innerText.includes('+JSON.stringify(witness)+')'),'nested vendor text');
  await c.shot('vendor-preserve-reopened');c.passed('DOCX-vendor-nested-story');
}

export async function mixedLegacyAnchors(c){
  const {t,read,expected}=await story(c,archived[0],'legacy-anchors','Archive A. ');
  const first=expected.records.find(x=>x.id==='1');
  assert.equal(first.placement,'inline');
  const embedded=expected.records.find(x=>x.objectKind==='embedded-object');
  assert.ok(embedded.previewResourceId&&embedded.objectResourceId);
  assert.equal(embedded.access,'preserve');
  const move={kind:'word.setImageProperties',drawingId:'1',placement:'floating',
    horizontalOffset:52,verticalOffset:97,horizontalRelativeFrom:'margin',verticalRelativeFrom:'page',wrap:'square'};
  await t.edit(()=>t.test.edit(move));
  const after=await read('image moved');
  const image=after.records.find(x=>x.id==='1');
  assert.equal(image.paragraphId,first.paragraphId);
  assert.equal(image.placement,'floating');
  assert.equal(image.anchor.horizontal.offset,52);assert.equal(image.anchor.vertical.offset,97);
  assert.equal(image.anchor.wrap,'square');
  const rest=data=>data.records.filter(x=>x.id!=='1');
  assert.deepEqual(rest(after),rest(expected));
  await t.round(async(stage,n)=>assert.deepEqual(await read('move '+stage),n?after:expected));
  const saved=await t.save();protectedParts(t,saved);
  assert.deepEqual(await read('cold'),after);
  await t.d.observe('.document-body [data-word-vml-image="tidal-vml-fallback"] img[src]');
  await t.d.observe('.document-body [data-word-embedded-object="archive-capsule-preview"] img[src]');
  await c.shot('mixed-legacy-reopened');c.passed('HX-11');
}
