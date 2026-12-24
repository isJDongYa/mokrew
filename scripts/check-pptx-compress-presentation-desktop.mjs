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
import { sourceFile, photo, sample, inspectPixels, crop } from './pptx-picture-edit-data-fixture.mjs';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';

const file = 'pptx-34-native-picture-batch-and-export.pptx';
export const compressionFixtures = [file,sourceFile];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const both = { hiddenShapes:true, unusedMasters:true };

function fixture(create, path) {
  const zip = unzipSync(readFileSync(path));
  const source = createCanvas(1440,1058);
  const g = source.getContext('2d');
  let seed = 535;
  for(let y=0;y<source.height;y+=6) for(let x=0;x<source.width;x+=6) {
    seed = (Math.imul(1664525,seed)+1013904223)>>>0;
    g.fillStyle = '#'+seed.toString(16).padStart(8,'0').slice(0,6);
    g.fillRect(x,y,6,6);
  }
  zip['ppt/media/image2.jpg'] = source.encodeSync('jpeg',95);
  const model = create(path,zipSync(zip));
  const run = (kind,fields) => model.apply({kind:'presentation.'+kind,...fields});
  try {
    run('setShapeHidden',{slideId:'256',shapeId:'8',hidden:true});
    run('setShapeHidden',{slideId:'257',shapeId:'2',hidden:true});
    run('duplicateSlide',{slideId:'257'});
    run('duplicateSlide',{slideId:'257'});
    run('addAnimation',{slideId:'257',shapeId:'2',preset:'appear',trigger:'onClick'});
    run('setSlideHidden',{slideId:'258',hidden:true});
    const masterPartPath = model.ast().presentation.masters[0].partPath;
    run('duplicateSlideMaster',{ masterPartPath,name:'Unused' });
    run('duplicateSlideMaster',{ masterPartPath,name:'Protected' });
    run('setSlideMasterPreserve',{ masterPartPath:model.ast().presentation.masters.at(-1).partPath,preserve:true });
    const serialized = model.serialize();
    const parts = unzipSync(serialized);
    const reopened=create(path,serialized);
    const page = reopened.ast().presentation.slides.find(s=>s.id==='259').partPath;
    reopened.close();
    parts[page] = Buffer.from(Buffer.from(parts[page]).toString().replace('</p:sld>',
      '<p:extLst><p:ext uri="{8A0409BE-8304-45E8-8D2D-AED955046192}"><proof:record xmlns:proof="urn:mokrew:preserve-test" spid="2"/></p:ext></p:extLst></p:sld>'));
    return zipSync(parts);
  } finally { model.close() }
}

export async function checkPptxCompressionDesktop(ctx) {
  const { tree,project,savedChecklistSamples,resize,openOffice,hit,evaluate,ui,until,activeDocument,host,
    shot,reopenSavedOffice,call,saveDocument,passed } = ctx;
  const { createPptxDocumentSession:create } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const output = savedChecklistSamples ?? project;
  const path = join(project,file);
  const source = fixture(create,path);
  writeFileSync(path,source);
  const input = unzipSync(source);
  const photoPath=join(project,sourceFile);
  const photoBytes=sample(readFileSync(photoPath),true);
  writeFileSync(photoPath,photoBytes);
  const reference = create(path,source,{archiveMode:'incremental'});
  const settings = {mode:'custom',ppi:300,quality:65,...both};
  const probe = args=>reference.preview({ view:'presentation-compression',settings,...args });
  const ref = probe({});
  const before = reference.ast().presentation;
  assert.equal(ref.state,'ready');
  assert.deepEqual(ref.deletions.map(d=>d.shapeId ?? d.masterPartPath),['8',before.masters.find(m=>m.name==='Unused').partPath]);
  assert.ok(reference.ast().source.opaqueMarkup.some(m=>m.namespaceUri==='urn:mokrew:preserve-test'));
  assert.ok(before.slides.find(s=>s.id==='257').animations.length);
  const pinned = before.masters.filter(m=>m.name!=='Unused').map(m=>m.partPath);
  const keep = before.slides.filter(s=>s.id!=='256').map(s=>s.partPath);
  const unchanged = probe({settings:{...settings,hiddenShapes:false,unusedMasters:false}});
  assert.deepEqual(unchanged.deletions,[]);
  reference.apply({kind:'presentation.setShapeHidden',slideId:'256',shapeId:'8',hidden:false});
  assert.throws(()=>probe({confirmation:ref.confirmation,output:'copy'}),/重新试算/);
  reference.close();
  const read = async (bytes, expected, clean) => {
    const doc=create(path,bytes);
    try {
      const p=doc.ast().presentation, main=p.slides[0];
      assert.equal(bytes.length,expected);
      assert.equal(main.elements.some(x=>x.id==='8'),!clean);
      assert.equal(p.masters.length,clean?2:3);
      assert.equal(p.masters.find(m=>m.name==='Protected').preserve,true);
      if(clean)assert.deepEqual(p.masters.map(m=>m.partPath),pinned);
      const zip=unzipSync(bytes);
      for (const k of keep) assert.deepEqual(zip[k],input[k],k);
      for (const s of p.slides.slice(1)) assert.ok(s.elements.find(e=>e.id==='2').hidden);
      assert.ok(p.slides.find(s=>s.id==='257').animations.length);
      assert.equal(p.slides.find(s=>s.id==='258').hidden,true);
      assert.ok(doc.ast().source.opaqueMarkup.some(m=>m.namespaceUri==='urn:mokrew:preserve-test'));
      const resource = main.elements.find(e=>e.id==='5').resourceId;
      const img = await loadImage(Buffer.from(zip[resource]));
      return {width:img.width,height:img.height,bytes:bytes.length,sha256:hash(bytes),keep,masters:p.masters.map(m=>m.name)};
    } finally {doc.close()}
  };
  const paper='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const selector='dialog.pptx-package-compress[open]';
  const ctl=name=>selector+' [aria-label='+JSON.stringify(name)+']';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const check=async state=> {
    const result = await until(()=>evaluate('(()=>{const d='+ui(selector)+';return d?.dataset.state && {...d.dataset}})()'),'compression preview '+state);
    assert.equal(result.state,state,JSON.stringify(result));
    for(const label of ['另存压缩副本','覆盖源文件']) assert.equal(await evaluate(ui(ctl(label))+'.disabled'),state!=='ready');
    return Number(result.after);
  };
  const open=async()=>{
    await hit('open File','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('compress entire presentation','[role=menuitem][aria-label="压缩演示文稿"]');
    return check('ready');
  };
  const set=(label,v)=>evaluate('(()=>{const c='+ui(ctl(label))+';c.value='+JSON.stringify(v)+';c.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const calculate=async state=>{await hit('recalculate',ctl('重新试算'));return check(state)};
  await resize(1700,1050);
  await openOffice(file,paper);
  const edit=()=>hit('enable presentation editing','.document-mode[aria-label="编辑"]');
  await edit();
  const initial=await status();
  const normal=await open();
  await set('压缩方式','target');
  await set('体积单位','1048576');
  await set('目标体积',8);
  assert.equal(await calculate('already'),source.length);
  await set('体积单位','1024');
  await set('目标体积',0.1);
  const impossible=await calculate('unreachable');
  await set('目标体积',140);
  const target=await calculate('ready');
  assert.ok(target<=140*1024);
  await hit('cancel whole deck compression',ctl('取消'));
  assert.equal((await status()).revision,initial.revision);
  assert.equal(hash(readFileSync(path)),hash(source));
  await open();
  await set('压缩方式','custom');
  await set('图片分辨率','300');
  const high=await calculate('ready');
  assert.equal(high,unchanged.after);
  for(const label of ['删除未被引用的隐藏形状','删除未使用的母版']) await hit('opt in '+label,ctl(label));
  const cleaned=await calculate('ready');
  assert.equal(cleaned,ref.after);
  await shot('pptx-preview-package-compression');
  const dir=join(output,'compressed');
  mkdirSync(dir,{recursive:true});
  const downloaded=join(dir,file.replace('.pptx','-压缩副本.pptx'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dir});
  try {
    await hit('export a clean and compact presentation',ctl('另存压缩副本'));
    await until(()=>existsSync(downloaded),'actual compact PPTX');
  } finally {await call('Page.setDownloadBehavior',{behavior:'default'})}
  const copy=await read(readFileSync(downloaded),cleaned,true);
  assert.deepEqual([copy.width,copy.height],[906,666]);
  assert.equal(hash(readFileSync(path)),hash(source));
  assert.equal((await status()).revision,initial.revision);
  await open();
  await hit('request confirmation',ctl('覆盖源文件'));
  await hit('return without writing',ctl('返回试算'));
  assert.equal(hash(readFileSync(path)),hash(source));
  await hit('request replacement',ctl('覆盖源文件'));
  await hit('approve replacement on test copy',ctl('确认覆盖'));
  const savedState=await until(async()=>{
    const r=await status();
    const msg = await evaluate(ui(selector+' output')+'?.textContent');
    if(msg && !msg.includes('→')) return {msg,revision:r.revision};
    return !msg && !r.dirty && {revision:r.revision};
  },'commit and save the one edit');
  assert.deepEqual(savedState,{revision:initial.revision+2});
  assert.equal((await status()).cursor,initial.cursor+1);
  const replacement=await read(readFileSync(path),normal,false);
  assert.deepEqual([replacement.width,replacement.height],[453,333]);
  const selected = async ()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'}))
    .content.presentation.slides[0].elements.find(e=>e.id==='5').resourceId;
  const changed=await selected();
  const history=label=>hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  await history('撤销');
  await until(async()=>await selected()==='ppt/media/image2.jpg','restore original resource');
  await history('重做');
  await until(async()=>await selected()===changed,'redo file compression');
  await saveDocument();
  await reopenSavedOffice(file,paper);
  assert.equal(await selected(),changed);
  await read(readFileSync(path),normal,false);
  await edit();
  await open();
  await set('压缩方式','custom');
  await set('图片分辨率','300');
  await set('图像质量','88');
  const noBenefit=await calculate('unchanged');
  assert.equal(noBenefit,normal);
  await set('图像质量','40');
  const reduced=await calculate('ready');
  assert.ok(reduced<normal);
  await hit('leave the second plan',ctl('取消'));
  assert.equal(readFileSync(path).byteLength,normal);
  const record={ before:source.length, initial:hash(source),normal,impossible,target,high,cleaned,copy,replacement,noBenefit,reduced };
  writeFileSync(join(output,'package-compression.json'),JSON.stringify(record,null,2)+'\n');
  writeFileSync(join(output,'package-compression-saved.pptx'),readFileSync(path));
  passed('U-S29 S30 S31 S32 active AST package bytes');

  await ctx.toggleMax(false);
  await openOffice(sourceFile,paper);
  if(await evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')'))await edit();
  const photoStatus=await status();
  const exports=[];
  for(const [choice,discard] of [['retain',false],['document',true],['discard',true]]) {
    const predicted=await open();
    assert.equal(await evaluate(ui(ctl('图片编辑数据'))+'.value'),'document');
    await set('图片编辑数据',choice);
    const expected=await calculate('ready');
    if(discard)assert.equal(predicted,expected);
    const impact=await evaluate(ui(selector+' .pptx-package-impact')+'.textContent');
    assert.equal(impact.includes('删除裁剪区域'),discard);
    assert.equal(impact.includes('删除原图'),discard);
    if(choice==='discard')await shot('pptx-compression-edit-data');
    const folder=join(dir,'original-'+choice);
    mkdirSync(folder,{recursive:true});
    const name=sourceFile.replace('.pptx','-压缩副本.pptx'),destination=join(folder,name);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
    try {
      await hit('export picture editing data '+choice,ctl('另存压缩副本'));
      await until(()=>existsSync(destination)&&readFileSync(destination).length===expected,'picture editing data copy');
    } finally {await call('Page.setDownloadBehavior',{behavior:'default'})}
    const bytes=readFileSync(destination);
    const doc=create(destination,bytes);
    try {
      const shape=doc.ast().presentation.slides[1].elements.find(item=>item.id==='5');
      assert.equal(!!shape.pictureSources.original,!discard);
      assert.deepEqual(shape.crop,discard?{left:0,top:0,right:0,bottom:0}:crop);
      const pkg=unzipSync(bytes);
      assert.equal(!!pkg[photo],!discard);
      if(!discard)assert.deepEqual(pkg[photo],unzipSync(photoBytes)[photo]);
      assert.equal(Buffer.from(pkg['ppt/slides/slide2.xml']).includes('a14:imgProps'),!discard);
      assert.equal(Buffer.from(pkg['ppt/slides/_rels/slide2.xml.rels']).includes('rIdOriginalBitmap'),!discard);
      const actual=await inspectPixels(bytes,shape.resourceId,discard);
      exports.push({choice,discard,expected,sha256:hash(bytes),actual,impact});
    } finally {doc.close()}
    assert.equal((await status()).revision,photoStatus.revision);
    assert.equal(hash(readFileSync(photoPath)),hash(photoBytes));
  }
  const report={file:sourceFile,source:hash(photoBytes),exports};
  writeFileSync(join(output,'package-compression-edit-data.json'),JSON.stringify(report,null,2)+'\n');
  passed('MX-006 retain, discard and document setting on actual compressed copies');
}
