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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { changedParts, sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, validateParts, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('recorded-show');
const { createPptxDocumentSession: open } = await runtime();
const file='regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx';
const source=sample(file), original=unzipSync(source);
const copies=[];
const doc=open(file,source);
const read=(doc,selector)=>doc.preview({view:'pptx-agent-ast',selector:{detail:true,...selector}}).pptx;
const scan=(doc,page)=>({
  show:read(doc,{scope:'slides'}).showProperties,
  lastView:read(doc,{scope:'overview'}).viewProperties.lastView,
  recording:read(doc,{scope:'timing',page}).showRecording,
});
const show=fields=>({kind:'presentation.setShowProperties',...fields});
const edit=command=>applyWithHistory(doc,command);
const properties='ppt/presProps.xml',slide='ppt/slides/slide1.xml';
async function verify(step,page=1){
  const expected=scan(doc,page);
  for(const archiveMode of archiveModes){
    const output=join(out,step+'-'+archiveMode+'.pptx');
    const data=writeCopy(doc,output,archiveMode,page===1?properties:undefined);
    const entries=unzipSync(data);
    assert.deepEqual(entries[slide],original[slide]);
    assert.deepEqual(entries['ppt/viewProps.xml'],original['ppt/viewProps.xml']);
    if(page===1)assert.deepEqual(changedParts(source,data),[properties]);
    const cold=open(output,data);
    try{
      const actual=scan(cold,page);
      assert.deepEqual(actual,expected);
      assert.equal(read(cold,{scope:'timing',page:page===1?3:1}).showRecording,undefined);
      const xml=Buffer.from(entries[properties]).toString();
      assert.equal(xml.includes('showMediaCtrls'),expected.show.showMediaControls!==undefined);
      assert.equal(xml.includes('laserClr'),expected.show.laserColor!==undefined);
      const schema=await validateParts(cold,slide,properties);
      copies.push({step,page,archiveMode,output:sha(data),slide:sha(entries[slide]),actual,schema});
    }finally{cold.close()}
  }
}
try{
  const start=scan(doc,1);
  assert.equal(start.show.showMediaControls,true);
  assert.equal(start.show.showBrowseStatus,false);
  assert.equal(start.show.laserColor,undefined);
  const {events,points,slideId}=start.recording;
  assert.equal(slideId,'256');
  assert.deepEqual(events.items.map(e=>[e.kind,e.timeMs,e.shapeId]),[
    ['triggerEvt',100,'2'],['playEvt',240,'90'],['seekEvt',820,'90'],['nullEvt',1000,'2'],['stopEvt',1200,'90']]);
  assert.equal(events.items[2].seekMs,420);
  assert.deepEqual(points.items.map(p=>[p.timeMs,p.x,p.y]),[[120,1219200,2255520],[360,1362000,2341000],[810,0,0]]);
  assert.deepEqual(read(doc,{scope:'timing',page:1,snapshot:doc.preview({view:'pptx-agent-ast'}).snapshot,offset:1,limit:1}).showRecording.events.items,[events.items[1]]);
  for(const values of [{showBrowseStatus:1},{showMediaControls:'false'},{laserColor:'bad'}]){
    rejectEdit(doc,show(values));
    assert.deepEqual(scan(doc,1),start);
  }
  edit(show({showMediaControls:false,showBrowseStatus:true,mode:'browse',laserColor:'#1b63ad'}));
  const active=scan(doc,1);
  assert.equal(active.lastView,start.lastView);
  assert.equal(active.show.laserColor,'#1B63AD');
  assert.equal(active.show.showMediaControls,false);
  assert.equal(active.show.showBrowseStatus,true);
  assert.deepEqual(active.recording,{...start.recording,laserColor:'#1B63AD'});
  await verify('explicit');
  edit(show({showBrowseStatus:null,showMediaControls:null,laserColor:null}));
  const absent=scan(doc,1);
  for(const key of ['laserColor','showMediaControls','showBrowseStatus'])assert.equal(Object.hasOwn(absent.show,key),false);
  await verify('omitted');
  edit(show({showBrowseStatus:false,showMediaControls:true,laserColor:'#2cd732'}));
  edit({kind:'presentation.moveSlide',slideId,position:2});
  const moved=scan(doc,3);
  assert.deepEqual(moved.recording,{...start.recording,laserColor:'#2CD732'});
  assert.equal(read(doc,{scope:'timing',page:1}).showRecording,undefined);
  await verify('reordered',3);
  assert.equal(sha(source),sha(sample(file)));
  writeFileSync(join(out,'show-extensions.json'),JSON.stringify({build,
    file,input:sha(source),start,copies},null,2)+'\n');
  console.log('PPTX slide show extensions and page-bound event records',copies.length);
}finally{doc.close()}
