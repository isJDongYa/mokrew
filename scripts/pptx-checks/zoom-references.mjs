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
import { unzipSync,zipSync } from 'fflate';
import { utf8,xml1,replace } from '../pptx-native-drawing-data.mjs';
import { apply, cmd, drawingCopies, shape, slide } from './support/drawing-copies.mjs';

const { bytes, evidence, exercise, finish } = drawingCopies('zoom-references');
const batch = commands => ({kind:'document.batch',commands});


const file='regressions/xsd-vendor-transitions/ms-pptx-zoom-attributes.pptx';
const section='{DAFAB3D3-AE38-4322-A846-4832979A7273}';
const first='{283EB840-7B64-45DF-8896-1D13A8B18790}';
const state=doc=>Object.fromEntries(['801','802','803','804'].map(id=>[id,shape(doc,id).zoom]));
function check(doc,outdated=false){
  const model=state(doc),item=model['801'].items[0],area=model['802'].items[0],summary=model['803'];
  assert.equal(item.creationId,398970145);
  assert.equal(item.returnToParent,false);assert.equal(area.returnToParent,true);
  assert.equal(area.sectionId,section);
  assert.equal(summary.layout,'fixedLayout');
  assert.equal(summary.items[0].title,'Review window');
  assert.deepEqual(summary.items[0],model['804'].items[0]);
  assert.equal(item.status,outdated?'missing-slide':'ready');assert.equal(area.status,outdated?'missing-section':'ready');
  assert.deepEqual(item.slideIds,outdated?[]:['257']);assert.deepEqual(area.slideIds,outdated?[]:['259','260']);
  assert.deepEqual(area.slideIds,summary.items[0].slideIds);
  const rendered=doc.preview({}).presentation.slides[0];
  for(const id of ['801','802','804']){
    const projected=rendered.elements.flatMap(e=>[e,...(e.children??[])]).find(e=>e.id===id);
    const action=shape(doc,id).clickAction;
    assert.deepEqual(projected.clickAction,action);
    assert.equal(action.kind,outdated?'unresolved':'slide');
    if(outdated)assert(!action.target&&!action.targetSlideId);
    else assert.equal(action.targetSlideId,id==='801'?'257':'259');
  }
  return model;
}
exercise({file,name:'target-reuse',code:'HX-21 MX-049 MX-050 MX-051',
  prepare:doc=>{
  const original=check(doc);
  const deletion={kind:'presentation.deleteSlide',slideId:'257'};
  assert.throws(()=>doc.apply(deletion),/incoming slide action/u);
  apply(doc,batch([
    cmd('setShapeAction','801',{action:null}),deletion,
    {kind:'presentation.duplicateSlide',slideId:'258',name:'Different slide at old position',position:1},
    {kind:'presentation.deleteSection',sectionId:section},
  ]),()=>check(doc),()=>check(doc,true));
  return {original,replacement:slide(doc,2).id};
}, verify:(doc,data)=>{
  assert.notEqual(slide(doc,2).id,'257');assert.equal(slide(doc,2).id,data.replacement);
  check(doc,true);
}, check:pkg=>{
  const xml=utf8(pkg[xml1]);
  assert(xml.includes('sldId="257"'));assert(xml.includes(section));
}});

const mixed=unzipSync(bytes(file));
replace(mixed,xml1,'cId="398970145"','cId="109875432"');
replace(mixed,xml1,/<psuz:summaryZmObj[^]*?<\/psuz:summaryZmObj>/u,entry=>entry+
  entry.replace(section,first).replace('000000000003','000000000004').replace('title="Review window"','title="Field checks"')
    .replace('rIdV004ZoomCard3','rIdV004ZoomCard1'));
replace(mixed,xml1,/<p:pic><p:nvPicPr><p:cNvPr id="804"[^]*?<\/p:pic>/u,entry=>entry.replace('id="804"','id="805"')
  .replaceAll('rIdV004ZoomCard3','rIdV004ZoomCard1').replaceAll('rIdV004ZoomTarget3','rIdV004ZoomTarget1')+entry);
function multi(doc,changed=false) {
  const items=shape(doc,'803').zoom.items;
  assert.deepEqual(items.map(item=>item.title),['Review window','Field checks']);
  assert.deepEqual(items[1].slideIds,['256','257','258']);
  assert.deepEqual(items[1].playback,['256','257']);
  assert.deepEqual(shape(doc,'805').zoom.items[0],items[1]);
  assert.deepEqual(shape(doc,'804').zoom.items[0],items[0]);
  assert.equal(items[0].status,changed?'missing-section':'ready');
  assert.equal(shape(doc,'801').zoom.items[0].status,'creation-mismatch');
  assert.equal(shape(doc,'801').clickAction.kind,'unresolved');
  return items;
}
exercise({file,name:'multiple-entries',code:'HX-21 MX-049 MX-050 MX-051',input:zipSync(mixed,{mtime:new Date(2001,0,1)}),
  prepare:doc=>{
  const before=multi(doc);
  apply(doc,{kind:'presentation.deleteSection',sectionId:section},()=>multi(doc),()=>multi(doc,true));
  return {before,after:multi(doc,true)};
}, verify:doc=>multi(doc,true),check:(pkg,original)=>assert.deepEqual(pkg[xml1],original[xml1])});

for(const id of ['801','802','803']) {
  const markup={'801':'sldZm','802':'sectionZm','803':'summaryZm'}[id];
  exercise({file,name:'delete-card-'+id,code:'HX-21',
  prepare:doc=>{
    const present=()=>slide(doc).elements.some(s=>s.id===id);
    apply(doc,cmd('deleteShape',id),()=>assert(present()),()=>assert(!present()));
    return {card:id,markup};
  },verify:doc=>assert(!slide(doc).elements.some(s=>s.id===id)),check:pkg=>{
    assert(!utf8(pkg[xml1]).includes(':'+markup+'>'));
    assert.equal(utf8(pkg[xml1]).split('<mc:AlternateContent ').length,3);
  }});
}
assert.equal(evidence.files.length,5);
finish();
