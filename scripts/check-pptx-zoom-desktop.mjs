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
import { createHash } from 'node:crypto';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { basename,join } from 'node:path';
import { pathToFileURL } from 'node:url';

const fixture='regressions/xsd-vendor-transitions/ms-pptx-zoom-attributes.pptx';
export const pptxZoomFixtures=[fixture];
const file=basename(fixture),show='.office-slideshow[open]',stage=show+' .office-slideshow-stage';
const tab='.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]';
const beginning='.document-ribbon:not([hidden]) button[aria-label="从头放映"]:not(:disabled)';
const card=id=>stage+' [data-presentation-shape="'+id+'"]';
export const showZoom=ctx=>run(ctx,false);
export const unavailableZoom=ctx=>run(ctx,true);

async function run(context,stale) {
  const {tree,project,openOffice,hit,call,until,ui,evaluate,mouseClick,resize,passed,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file),source=readFileSync(path);
  const session=open(path,source);
  try {
    session.apply({kind:'presentation.setShowProperties',selection:{kind:'all'},loop:false,useTimings:false});
    if(stale){
      const sectionId=session.ast().presentation.sections[1].id;
      session.apply({kind:'presentation.setShapeAction',slideId:'256',shapeId:'801',action:null});
      session.apply({kind:'presentation.deleteSlide',slideId:'257'});
      session.apply({kind:'presentation.duplicateSlide',slideId:'258',position:1,name:'New occupant'});
      session.apply({kind:'presentation.deleteSection',sectionId});
    }
    writeFileSync(path,session.serialize());
  } finally {session.close()}
  await resize(1680,1000);
  await openOffice(file,'.document-body .slide-surface[data-document-page="1"]');
  await hit('edit the P239 local copy','.document-mode[aria-label="编辑"]');
  await hit('open the slideshow ribbon',tab);
  await hit('show the complete deck',beginning);
  const rows=[];
  const at=async (action,id)=>{
    await until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(id)),action+' → '+id);
    rows.push({action,id});
  };
  const key=async (key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const click=async id=>{
    await until(()=>evaluate('Boolean('+ui(card(id))+'?.getClientRects().length)'),'real zoom preview '+id);
    await mouseClick(card(id));
  };
  await at('open P239','256');
  if(stale){
    for(const id of ['801','802','804']){
      assert.equal(await evaluate(ui(card(id))+'.getAttribute("aria-disabled")'),'true');
      await click(id);
      await at('blocked '+id,'256');
    }
  } else {
    for(const id of ['802','804']){
      await click(id);await at('open '+id,'259');
      await key('ArrowRight',39);await at('advance within section','260');
      await key('ArrowRight',39);await at('return to zoom parent','256');
    }
    await click('801');await at('slide 801','257');
    await key('ArrowRight',39);await at('no return, skip hidden slide','259');
  }
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(show)),'close show');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    const hash=data=>createHash('sha256').update(data).digest('hex');
    const report={build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),fixture,stale,source:hash(source),input:hash(readFileSync(path)),rows};
    writeFileSync(join(savedChecklistSamples,stale?'stale-zoom.json':'show-zoom.json'),JSON.stringify(report,null,2)+'\n');
  }
  passed('HX-21','MX-049','MX-050','MX-051');
}
