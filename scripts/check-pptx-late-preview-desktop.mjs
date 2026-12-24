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
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const file = 'pptx-17-master-layout-design.pptx';
const media = 'pptx-55-audio-video-captions.pptx';
const pictures = 'pptx-69-image-only-shoreline-report.pptx';
export const pptxLatePreviewFixtures = [file,media,pictures];
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const page = n => '.office-center .document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const nav = n => '.office-nav [data-slide-number="'+n+'"]';
const quick = label => '.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)';

export async function checkPptxLatePreviewDesktop(context) {
  const { activeDocument,openOffice,reopenSavedOffice,saveDocument,project,tree,evaluate,ui,until,resize,shot,passed,hit,
    host,savedChecklistSamples } = context;
  const {createPptxDocumentSession:open} = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path = join(project,file);
  const image = (name,part) => Buffer.from(unzipSync(readFileSync(join(project,name)))[part]);
  const before = image(pictures,'ppt/media/image.png');
  const after = image(media,'ppt/media/inspection-original.png');
  const session = open(path,readFileSync(path));
  const masterPartPath = session.ast().presentation.slides[0].master.partPath;
  const rows = [];
  const slides = [];
  try {
    for (const i of [0,1]) {
      const slideId = session.ast().presentation.slides[i].id;
      session.apply({kind:'presentation.addImage',slideId,name:'Review raster',mimeType:'image/png',
        bounds:{x:200000,y:3350000,width:2500000,height:1625000},dataBase64:before.toString('base64')});
      const slide = session.ast().presentation.slides[i];
      const item = slide.elements.find(e=>e.name==='Review raster');
      slides.push({slideId,shapeId:item.id,title:slide.elements.find(e=>e.id==='2').text});
    }
    writeFileSync(path,session.serialize());
  } finally {session.close()}
  await resize(1560,960);
  await openOffice(file,page(1));
  const dispatch = async (name,fields={})=>host.runtime.dispatch(name,{id:await activeDocument(),...fields});
  const status = ()=>dispatch('document.status');
  const load = async n => {
    const expected = await status();
    await until(()=>evaluate(ui(page(n))+'?.dataset.documentRevision==="'+expected.revision+'"'),'render '+n+' / '+expected.revision);
    return expected;
  };
  const report = async (phase,n,changed) => {
    const state = await load(n);
    const {slideId,shapeId,title}=slides[n-1];
    const view = await dispatch('document.preview');
    assert.equal(view.document.revision,state.revision);
    assert.equal(view.document.astRevision,state.astRevision);
    const slide = view.content.presentation.slides[n-1];
    const fonts = slide.theme.fonts;
    assert.equal(fonts.majorLatin==='Georgia',changed);
    const expected = digest(changed && n===1 ? after : before);
    const item = slide.elements.find(e=>e.id===shapeId);
    const asset = await dispatch('document.resource',{revision:state.revision,resource:item.resourceId.replace(/^echo-resource:/u,'')});
    assert.equal(digest(Buffer.from(asset.base64,'base64')),expected);
    const shown = await evaluate(`(() => {
      const canvas=${ui(page(n))};
      const img=canvas.querySelector('[data-slide-text-object="slide:${shapeId}"] img');
      const heading=[...canvas.querySelectorAll('.slide-shape span')].find(span=>span.textContent===${JSON.stringify(title)});
      return {revision:canvas.dataset.documentRevision,ast:canvas.dataset.astRevision,slideId:canvas.dataset.slideId,
        source:img?.src,decoded:img?.naturalWidth,font:heading&&getComputedStyle(heading).fontFamily,
        objects:[...canvas.querySelectorAll('[data-slide-text-object]')].map(node=>node.dataset.slideTextObject)};
    })()`);
    const {source,...visible} = shown;
    assert.equal(shown.revision,String(state.revision));
    assert.equal(shown.ast,String(state.astRevision));
    assert.equal(shown.slideId,slideId);
    if (n===1) assert.equal(shown.font.includes('Georgia'),changed);
    else {
      assert.match(shown.font,/Aptos|Arial/u);
      assert.equal(shown.font.includes('Georgia'),false);
    }
    assert.ok(shown.decoded>0);
    assert.equal(digest(Buffer.from(source.split(',')[1],'base64')),expected);
    assert.deepEqual(shown.objects.filter(id=>id.startsWith('slide:')),slide.elements.map(e=>'slide:'+e.id));
    rows.push({phase,...visible,expected});
  };
  await report('before',1,false);
  await evaluate(`(() => {
    const decode=HTMLImageElement.prototype.decode;
    const gate=window.latePicture={records:[],hold:false,restore(){HTMLImageElement.prototype.decode=decode}};
    HTMLImageElement.prototype.decode=function() {
      const result=decode.call(this);
      const canvas=this.closest('[data-document-page="1"]');
      if(!gate.hold || !canvas || !this.classList.contains('preview-image')) return result;
      gate.hold=false;
      const record={image:this,revision:canvas.dataset.projectedAstRevision};
      gate.records.push(record);
      return new Promise((resolve,reject)=>{
        result.then(()=>{record.ready=true;record.release=()=>resolve()},reject);
      });
    };
  })()`);
  const arm = () => evaluate('window.latePicture.hold=true');
  const hold = i => until(()=>evaluate('window.latePicture.records['+i+']?.ready'),'delay a decoded frame '+i);
  const release = async i => {
    const old = await evaluate(`(async()=>{
      const record=window.latePicture.records[${i}];
      record.release();
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
      return {revision:record.revision,mounted:record.image.isConnected,source:record.image.hasAttribute('src')};
    })()`);
    assert.equal(old.mounted,false);
    assert.equal(old.source,false);
    return old;
  };
  const retired = [];
  try {
    await arm();
    await hit('edit visible slide','.document-mode[aria-label="编辑"]');
    await hold(0);
    const base = await status();
    assert.equal(await evaluate('window.latePicture.records[0].revision'),String(base.astRevision));
    const command = {kind:'document.batch',commands:[
      {kind:'presentation.setSlideMasterFonts',masterPartPath,fonts:{majorLatin:'Georgia'}},
      {kind:'presentation.replaceImage',slideId:slides[0].slideId,shapeId:slides[0].shapeId,
        mimeType:'image/png',dataBase64:after.toString('base64')},
    ]};
    await arm();
    const apply = await dispatch('document.command',{revision:base.revision,command});
    await hold(1);
    assert.equal(await evaluate('window.latePicture.records[1].revision'),String((await status()).astRevision));
    await hit('undo the master and image before decoding finishes',quick('撤销'));
    await until(async()=> (await status()).revision>apply.revision,'undo the pending revision');
    await report('undo',1,false);
    retired.push(await release(1));
    retired.push(await release(0));
    await report('retired edit arrives',1,false);
    await arm();
    await hit('redo the master and image',quick('重做'));
    await hold(2);
    await hit('switch before the new image finishes decoding',nav(2));
    await report('other slide',2,true);
    retired.push(await release(2));
    await report('retired first slide arrives',2,true);
    await hit('revisit first slide',nav(1));
    await report('redo visible',1,true);
    await shot('pptx-late-preview-master-and-image');
    await saveDocument();
    await reopenSavedOffice(file,page(1));
    await report('cold',1,true);
  } finally {
    await evaluate('window.latePicture.records.forEach(item=>item.release?.());window.latePicture.restore()');
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'late-preview.json'),JSON.stringify({file,masterPartPath,rows,retired},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'late-preview.pptx'),readFileSync(path));
  }
  passed('PL-34');
}
