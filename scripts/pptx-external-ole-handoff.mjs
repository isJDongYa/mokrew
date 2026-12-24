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
// P098 local static placement. Do not invoke an embedded object or a linked application.
import assert from 'node:assert/strict';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { changedParts, runHandoff, sha256 } from './pptx-external-agent-roundtrip.mjs';

export const oleFile='pptx-51-ole-embedded-linked-and-fallback.pptx';
export const olePhase=process.env.MOKREW_PPTX_OLE_PHASE;
const saveAs=process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS==='1';
const caption='Available, missing and undecodable thumbnails stay attached to their objects.';
const target={slideId:'256',shapeId:'4'};
const note={slideId:'257',shapeId:'3'};
export function expectedOle(changed){
  assert.ok(['A','B','C','verify'].includes(olePhase));
  const hasB=(olePhase==='B'?changed:olePhase!=='A');
  const final=olePhase==='verify'||olePhase==='C'&&changed;
  const direction=['A','C'].includes(olePhase)?'MW':'WM';
  // In the External-first run B is typed in Mokrew. In the reverse direction
  // use digits to avoid submitting a pending macOS IME composition.
  const tag = direction==='MW'?'209802':'WM098-B-';
  const text=caption+(hasB?' '+tag+Number(saveAs):'');
  return {text,position:{x:olePhase==='A'&&!changed?750000:965265,y:final?1943510:1800000,width:5100000,height:2700000}};
}
export async function inspectOle(read,changed) {
  const expected=expectedOle(changed);
  const {capabilities}=await read({scope:'capabilities',...target});
  const {shape}=await read({scope:'shape',...target});
  const embedded=shape.embeddedObject;
  assert.equal(shape.type,'embedded-object');
  assert.equal(embedded.kind,'embedded');
  assert.equal(embedded.name,'Valve workbook');
  assert.equal(embedded.programId,'Excel.Sheet.12');
  assert.equal(embedded.fallback.mimeType,'image/png');
  assert.equal(capabilities.placement.command,'presentation.setShapeTransform');
  assert.equal(capabilities.placement.status,'candidate');
  assert.deepEqual(shape.bounds,expected.position);
  const other=(await read({scope:'shape',slideId:'256',shapeId:'5'})).shape;
  assert.equal(other.embeddedObject.name,'Archived incident report');
  assert.deepEqual(other.bounds,{x:6200000,y:1800000,width:5100000,height:2700000});
  const {paragraphs}=await read({scope:'text',...note,detail:true});
  const text=paragraphs.items[0].text;
  assert.equal(text,expected.text);
  const link=(await read({scope:'shape',slideId:'257',shapeId:'4'})).shape.embeddedObject;
  assert.equal(link.externalTarget,'https://example.invalid/inspection/linked-valve.xlsx');
  // Track the first damaged object explicitly. An external editor first strips
  // the link-only OLE payload, then removes that empty frame on its next save.
  const roster=(await read({scope:'slide',slideId:'257'})).shapes.items;
  const middle=roster.find(item=>item.shapeId==='5');
  const middleType=middle?.type ?? 'absent';
  assert.equal(middleType,olePhase==='A'?'embedded-object':olePhase==='verify'?'absent':'graphic');
  const legacy=(await read({scope:'shape',slideId:'257',shapeId:'6'})).shape.embeddedObject;
  assert.equal(legacy.externalTarget,link.externalTarget);
  return {bounds:shape.bounds,text,embedded,placement:capabilities.placement,other:other.embeddedObject,
    link,middle:middleType,unrelatedLinkRetained:middleType==='embedded-object',legacy};
}
function mutation(){
  const next=expectedOle(true);
  if(olePhase==='B')return {kind:'presentation.setShapeTextCharacters',...note,
    replacements:[{paragraphIndex:0,runIndex:0,expected:caption,text:next.text}]};
  return {kind:'presentation.setShapeTransform',...target,bounds:next.position};
}
export function checkOleParts(before,after,state) {
  const modified=changedParts(before,after);
  const page=olePhase==='B'?2:1;
  assert.deepEqual(modified,olePhase==='verify'?[]:['ppt/slides/slide'+page+'.xml']);
  const parts=unzipSync(after);
  const bytes=object=>({file:sha256(parts[object.sourcePartPath]),image:sha256(parts[object.fallback.resourceId])});
  const workbook=bytes(state.embedded),incident=bytes(state.other);
  assert.equal(workbook.file,'60d8e2a7b623e8d32ccc67e04b7a3c20883e4d253a3194b11af1130a6ea6e956');
  assert.equal(incident.file,'d91d58507c90886d60c4fb1def0a76ba0c7aa3dab79b190e7ee525b1b8a66a13');
  return {modified,workbook,incident,middle:state.middle};
}
if(process.argv[1]&&pathToFileURL(resolve(process.argv[1])).href===import.meta.url){
  await runHandoff(resolve(process.argv[2]),resolve(process.argv[3]),{
    inspect:inspectOle,command:olePhase==='verify'?undefined:mutation,packageCheck:checkOleParts,saveAs,
  });
}
