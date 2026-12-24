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
import { basename,join } from 'node:path';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import { unzipSync,zipSync } from 'fflate';
import { createCanvas,loadImage } from '@napi-rs/canvas';

const media='pptx-59-unsupported-media-and-poster.pptx';
const models='pptx-81-reusable-survey-prism-model.pptx';
const dual='regressions/pptx-107-native-model-sources.pptx';
const ole='pptx-51-ole-embedded-linked-and-fallback.pptx';
export const pptxStaticPreviews=[media,models,dual,ole];
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const raster='ppt/media/survey-prism-preview.png';
const poster='ppt/media/inspection-original.png';
const glb='ppt/media/survey-prism.glb';
const part='ppt/slides/slide1.xml';
const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const nav=n=>'.office-nav [data-slide-number="'+n+'"]';
const replace=(file,edit)=>{
  const pack=unzipSync(readFileSync(file));
  const xml=Buffer.from(pack[part]).toString();
  const changed=edit(xml);
  assert.notEqual(xml,changed);
  pack[part]=Buffer.from(changed);
  writeFileSync(file,zipSync(pack));
};
export async function checkStaticPreviews(context) {
  const {activeDocument,project,tree,resize,openOffice,host,evaluate,ui,until,shot,passed,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const file=name=>join(project,basename(name));
  const results=[];
  await resize(1570,1000);
  if(savedChecklistSamples)mkdirSync(savedChecklistSamples,{recursive:true});
  // Remove bindings on independent copies. Internal targets that go missing
  // are tested separately, since the OPC graph then cannot be opened safely.
  for(const [name,missing] of [[media,'ppt/media/authored-mp4-part2.mp4'],[media,poster],[models,glb],[models,raster]]) {
    const pack=unzipSync(readFileSync(file(name)));
    assert.ok(pack[missing]);
    delete pack[missing];
    if(missing===poster||missing===raster) {
      const d=open(name,zipSync(pack));
      const {metadata}=d.preview({view:'pptx-agent-page',selector:{page:1,width:640}});
      assert.ok(metadata.limitations.includes(missing===poster?'missing-poster:5':'missing-model-preview:87'));
      d.close();
    } else {
      assert.throws(()=>open(name,zipSync(pack)),err=>err.diagnostic.code==='broken-relationship'
        && missing.endsWith(basename(err.diagnostic.location.target)));
    }
  }
  replace(file(media),xml=>xml.replace(' r:link="rIdClassicAVI"','')
    .replace(/(r:link="rIdMP4Part2"[\s\S]*?) r:embed="rIdFixturePoster"/u,'$1'));
  replace(file(models),xml=>xml.replace(' r:embed="rIdEmbeddedPrism"','')
    .replace(/(r:link="rIdPrismArchive"[\s\S]*?<a:blip) r:embed="rIdPrismPreview"/u,'$1'));
  replace(file(dual),xml=>xml.replace('<am3d:blip r:embed="rIdPrismPreview"/>','<am3d:blip/>')
    .replace('<a:blip r:embed="rIdPrismPreview"/>','<a:blip/>'));
  for(const name of pptxStaticPreviews) {
    const input=readFileSync(file(name));
    const d=open(name,input);
    const n=name===ole?2:1;
    const deck=d.ast().presentation;
    const slide=deck.slides[n-1];
    const width=1280;
    const {metadata,bytes,snapshot}=d.preview({view:'pptx-agent-page',selector:{page:n,width}});
    const exported=[];
    await d.exportPages({snapshot,width,slideIds:[slide.id]},value=>{
      exported.push(value.metadata);
      assert.equal(sha(value.bytes),sha(bytes));
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,basename(name)+'.png'),value.bytes);
    });
    assert.deepEqual(exported.map(m=>m.limitations),[metadata.limitations]);
    const print=()=>d.preview({view:'presentation-print-page',snapshot,slideId:slide.id});
    if(name===ole||name===dual)assert.throws(print,/页面资源不完整/u);
    else assert.deepEqual(print().limitations,metadata.limitations);
    const canvas=createCanvas(width,metadata.height).getContext('2d');
    canvas.drawImage(await loadImage(Buffer.from(bytes)),0,0);
    const checks=[];
    const inspectPixels=(id,placeholder)=>{
      const shape=slide.elements.find(s=>s.id===id);
      const {x,y,width:w,height:h}=shape.bounds;
      const sx=width/deck.slideSize.width,sy=metadata.height/deck.slideSize.height;
      const a=canvas.getImageData(Math.round(x*sx)+4,Math.round(y*sy)+4,Math.round(w*sx)-8,Math.round(h*sy)-8).data;
      let background=0,warning=0;
      const colors=new Set();
      for(let i=0;i<a.length;i+=4) {
        const rgb=a[i]*65536+a[i+1]*256+a[i+2];
        colors.add(rgb);
        if(rgb===0xeff2f6)background++;
        if(rgb===0x586a80)warning++;
      }
      if(placeholder)assert.ok(background>100&&warning>20,`${name}:${id} ${background} ${warning}`);
      else assert.ok(colors.size>8&&background<a.length/8,`${name}:${id} ${colors.size}`);
      checks.push({id,placeholder,background,warning,colors:colors.size,digest:sha(a)});
    };
    const flags=expected=>expected.forEach(flag=>assert.ok(metadata.limitations.includes(flag),JSON.stringify(metadata.limitations)));
    const previous=unzipSync(input);
    const read=async selector=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{page:n,...selector}})).content.pptx;
    await openOffice(basename(name),page(1));
    const edit='.document-mode[aria-label="编辑"]';
    const mode=await until(()=>evaluate('('+ui(edit)+'?"reader":'+ui(nav(1))+'?"edit":null)'),'settle slide mode');
    if(mode==='reader')await context.hit('show editable thumbnails',edit);
    await until(()=>evaluate('Boolean('+ui(nav(1))+')'),'navigation thumbnails');
    const uiChecks=[];
    const observe=async(selector,expectation)=>{
      for(const scope of [page(n),nav(n)]) {
        const query=scope+' '+selector;
        const summary=await until(()=>evaluate(`(() => {
          const node=${ui(query)};
          if(!node)return;
          const image=node.querySelector('img:not([hidden])');
          if(${expectation.image?'true':'false'}&&(!image||!image.complete||!image.naturalWidth))return;
          return {title:node.title,image:image?.naturalWidth??0,dataset:{...node.dataset}};
        })()`),'inspect '+query);
        if(expectation.image)assert.ok(summary.image);
        if(expectation.title)assert.ok(summary.title.includes(expectation.title),JSON.stringify(summary));
        uiChecks.push({query,...summary});
      }
    };
    if(name===media) {
      flags(['missing-media-source:4','missing-poster:5']);
      inspectPixels('4',false); inspectPixels('5',true);
      assert.equal(metadata.resources[poster],sha(previous[poster]));
      for(const [shapeId,source,cover] of [['4','missing','embedded'],['5','embedded','missing']]) {
        const live=(await read({scope:'shape',shapeId,detail:true})).shape;
        assert.deepEqual([live.media.source,live.media.poster],[source,cover]);
        const issue=metadata.review.objects.find(i=>i.shapeId===shapeId);
        assert.deepEqual([issue.media.source,issue.media.poster],[source,cover]);
      }
      await observe('[data-slide-media-source="missing"]',{title:'缺少媒体源',image:true});
      await observe('[data-poster-status="missing"]',{title:'缺少视频封面'});
    } else if(name===models||name===dual) {
      const ids=name===models?['87','88']:['87'];
      for(const shapeId of ids) {
        const absent=name===dual;
        const issue=absent?'missing-model-preview':shapeId==='87'?'missing-model':'missing-model-picture';
        const preview=absent?'unavailable':shapeId==='87'?'fallback-picture':'model-raster';
        const source=absent?'embedded':shapeId==='87'?'missing':'external';
        flags([issue+':'+shapeId]);
        inspectPixels(shapeId,absent);
        const entry=metadata.review.objects.find(i=>i.issue===issue+':'+shapeId);
        const live=(await read(entry.model.selector)).models.items[0];
        for(const model of [entry.model,live]) {
          assert.equal(model.preview,preview);
          assert.equal(model.source,source);
          assert.equal(model.previewResourceId,absent?undefined:raster);
          assert.deepEqual(model.issues,[issue]);
        }
        if(!absent)assert.equal(metadata.resources[raster],sha(previous[raster]));
        await observe('[data-model-issues~="'+issue+'"]',{image:!absent,
          title:absent?'缺少三维模型预览图':shapeId==='87'?'缺少三维模型':'缺少替代图片'});
      }
      assert.equal(await evaluate("performance.getEntriesByType('resource').some(e=>e.name.includes('example.invalid'))"),false);
    } else {
      flags(['missing-object-preview:5','unsupported-image:ppt/media/ole-empty.emf']);
      assert.equal(metadata.failureCount,1);
      assert.equal(metadata.failures[0].shapeId,'6');
      for(const id of ['4','5','6'])inspectPixels(id,id!=='4');
      for(const id of ['4','5','6']) {
        const attachment=(await read({scope:'shape',shapeId:id,detail:true})).shape.embeddedObject;
        assert.equal(attachment.fallback?.mimeType,({'4':'image/png','6':'image/x-emf'})[id]);
      }
      const before=slide.elements.find(s=>s.id==='6').bounds;
      d.apply({kind:'presentation.setShapeTransform',slideId:slide.id,shapeId:'6',bounds:{...before,x:before.x+12700}});
      d.undo(); d.redo();
      const edited=d.serialize();
      const current=unzipSync(edited);
      for(const key of Object.keys(previous))if(key!==slide.partPath)assert.deepEqual(current[key],previous[key],key);
      const cold=open(name,edited);
      const object=cold.ast().presentation.slides[1].elements.find(s=>s.id==='6');
      assert.equal(object.bounds.x,before.x+12700);
      assert.equal(object.embeddedObject.fallback.resourceId,'ppt/media/ole-empty.emf');
      assert.equal(cold.preview({view:'pptx-agent-page',selector:{page:n,width}}).metadata.failures[0].reason,'unsupported-image');
      cold.close();
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'retained-emf.pptx'),edited);
    }
    assert.equal(sha(readFileSync(file(name))),sha(input));
    results.push({name,source:sha(input),n,checks,uiChecks,sha:sha(bytes),limitations:metadata.limitations,
      failures:metadata.failures,print:metadata.incomplete?'blocked':'ok'});
    await shot('static-preview-'+basename(name,'.pptx')); await context.toggleMax(false);
    d.close();
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'static-previews.json'),JSON.stringify(results,null,2)+'\n');
  passed('PL-31','SH-12');
}

const appearances=[
  ['pptx-24-picture-colour-and-luminance.pptx',2,'8','effects'],
  ['pptx-43-native-contours-and-fills.pptx',1,'6','fill'],
  ['pptx-74-native-text-warp-and-wordart.pptx',1,'741','text-warp'],
  ['pptx-77-native-character-effects-and-3d.pptx',4,'774','text-3d'],
  ['pptx-73-native-shape-picture-appearance.pptx',3,'4','drawing-3d'],
  ['pptx-68-editable-ink-and-show-annotations.pptx',1,'70','ink'],
  ['regressions/xsd-declarations/pptx-v004-43-native-contours-and-fills.pptx',2,'7','reflection-transform'],
];
export const pptxAppearanceFixtures=appearances.map(row=>row[0]);

export async function checkPptxAppearanceAreas(context) {
  const {activeDocument,project,tree,resize,openOffice,host,evaluate,ui,until,call,passed,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const results=[];
  if(savedChecklistSamples)mkdirSync(savedChecklistSamples,{recursive:true});
  await resize(1550,1010);
  for(const [file,n,id,reason] of appearances) {
    const path=join(project,basename(file));
    const source=readFileSync(path), d=open(file,source);
    const slide=d.ast().presentation.slides[n-1];
    const shape=slide.elements.find(s=>s.id===id);
    const {metadata,snapshot,bytes}=d.preview({view:'pptx-agent-page',selector:{page:n,width:1280}});
    const issue=metadata.review.objects.find(o=>o.shapeId===id&&o.reason===reason);
    const {appearance}=issue;
    assert.equal(appearance.coverage,reason==='reflection-transform'?'approximate':'not-rendered');
    assert.equal(appearance.shapeId,id);
    assert.equal(metadata.review.visualFidelityVerified,false);
    assert.equal(metadata.review.requiresAstReview,true);
    const output=[];
    await d.exportPages({snapshot,width:1280,slideIds:[slide.id]},item=>output.push(item));
    assert.equal(output.length,1);
    const rendered=output[0];
    assert.equal(sha(rendered.bytes),sha(bytes));
    assert.ok(rendered.metadata.appearanceCrops.some(c=>JSON.stringify(c)===JSON.stringify(appearance)));
    assert.ok(rendered.metadata.limitations.includes(reason+':'+id));
    const {x,y,width,height}=appearance.pixels;
    assert.ok(x>=0&&y>=0&&width>0&&height>0&&x+width<=metadata.width&&y+height<=metadata.height);
    const cx=(shape.bounds.x+shape.bounds.width/2)*metadata.width/metadata.size.width;
    const cy=(shape.bounds.y+shape.bounds.height/2)*metadata.height/metadata.size.height;
    assert.ok(x<cx&&cx<x+width&&y<cy&&cy<y+height);
    await openOffice(basename(file),page(1));
    await context.hit('single slide view','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
    if(n>1)await context.valueOf('.document-reading-controls:not([hidden]) .slide-picker',String(n));
    const target=page(n)+' [data-slide-text-object="slide:'+id+'"]';
    await until(()=>evaluate('Boolean('+ui(target)+')'),'authored '+reason+' on canvas');
    const agent=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
      view:'pptx-agent-ast',selector:{...issue.selector,detail:true}})).content.pptx;
    assert.equal(agent.shape.shapeId,id);
    assert.deepEqual(agent.shape.bounds,shape.bounds);
    const {properties}=agent;
    const actual=agent.shape;
    const parameters=({
      effects:actual.pictureEffects?.items,fill:actual.fill,'text-warp':properties?.textWarp,
      'text-3d':properties?.textRotation3d,'drawing-3d':actual.appearance3d?.scene,
      ink:actual.ink&&{brush:actual.ink.brushes.items[0],traces:actual.ink.traces.items.map(({id,type,pointCount})=>({id,type,pointCount}))},
      'reflection-transform':actual.effects?.items.find(effect=>effect.type==='reflection'),
    })[reason];
    assert.ok(parameters,reason);
    const dom=await until(()=>evaluate(`(async()=>{
      await document.fonts.ready;
      await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
      const root=${ui(target)}, surface=${ui(page(n))};
      const img=root.querySelector('img');
      if(img&&(!img.complete||!img.naturalWidth))return;
      const mirror=root.querySelector('[data-shape-reflection],[data-picture-reflection]');
      return {node:root.getBoundingClientRect().toJSON(),surface:surface.getBoundingClientRect().toJSON(),
        logical:['left','top','width','height'].map(name=>parseFloat(root.style[name])/100),
        transforms:root.style.transform,dpr:devicePixelRatio, img:img?.naturalWidth,pattern:root.querySelector('pattern path')?.getAttribute('stroke'),
        warp:root.querySelector('[data-slide-word-art]')?.dataset.slideWordArt,
        rotation:root.querySelector('[data-slide-text-rotation]')?.dataset.slideTextRotation,
        camera:root.dataset.slideThreeDimensional||root.querySelector('[data-slide-three-dimensional]')?.dataset.slideThreeDimensional,
        strokes:Array.from(root.querySelectorAll('.office-slide-ink polyline'),line=>line.getAttribute('stroke')),
        reflection:mirror?.firstElementChild.style.transform};
    })()`),'paint '+reason);
    if(reason==='effects') {
      assert.deepEqual(parameters.map(e=>e.kind),['alphaModFix','clrChange','lum','alphaModFix']);
      assert.equal(parameters[2].brightness,14);
      assert.ok(dom.img>0);
    } else if(reason==='fill') {
      assert.equal(parameters.preset,'diagCross');
      assert.equal(dom.pattern,parameters.foreground.color);
    } else if(reason==='text-warp') {
      assert.equal(parameters.preset,'textArchUp');
      assert.equal(dom.warp,parameters.preset);
    } else if(reason==='text-3d') {
      assert.equal(dom.rotation,[parameters.x,parameters.y,parameters.z].join(','));
    } else if(reason==='drawing-3d') {
      assert.equal(parameters.camera.rotation.longitude,45);
      assert.equal(dom.camera,parameters.camera.preset);
    } else if(reason==='ink') {
      assert.equal(parameters.brush.color,'#256383');
      assert.deepEqual(dom.strokes,['#256383','#a34732']);
      assert.equal(parameters.traces.filter(t=>t.type==='penUp').length,1);
      assert.equal(dom.strokes.length,parameters.traces.filter(t=>t.type!=='penUp').length);
    } else {
      assert.equal(parameters.scaleX,50);
      assert.match(dom.reflection,/scale\(0\.5, -1\)/u);
    }
    const {surface,node}=dom;
    const [offsetX,offsetY,w,h]=dom.logical;
    assert.ok(Math.abs(offsetX+w/2-cx/metadata.width)<.00001,JSON.stringify({dom,cx}));
    assert.ok(Math.abs(offsetY+h/2-cy/metadata.height)<.00001,JSON.stringify({dom,cy}));
    if(reason==='drawing-3d') {
      assert.ok(node.width>0&&node.height>0&&dom.transforms.length>0,JSON.stringify(dom));
    } else {
      assert.ok(Math.abs(node.x+node.width/2-(surface.x+cx*surface.width/metadata.width))<2,JSON.stringify(dom));
      assert.ok(Math.abs(node.y+node.height/2-(surface.y+cy*surface.height/metadata.height))<2,JSON.stringify(dom));
    }
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'surface-'+reason+'.png'),
      Buffer.from((await call('Page.captureScreenshot',{format:'png'})).data,'base64'));
    const screen=await call('Page.captureScreenshot',{format:'png',clip:{x:surface.x+x*surface.width/metadata.width,
      y:surface.y+y*surface.height/metadata.height,width:width*surface.width/metadata.width,
      height:height*surface.height/metadata.height,scale:1}});
    const left=await loadImage(Buffer.from(screen.data,'base64')), right=await loadImage(Buffer.from(rendered.bytes));
    const canvas=createCanvas(width*2,height),ctx=canvas.getContext('2d');
    ctx.drawImage(left,0,0,width,height);
    ctx.drawImage(right,x,y,width,height,width,0,width,height);
    const a=ctx.getImageData(0,0,width,height).data,b=ctx.getImageData(width,0,width,height).data;
    const unique=new Set();
    let changed=0;
    for(let i=0;i<a.length;i+=4) {
      unique.add(a[i]*65536+a[i+1]*256+a[i+2]);
      if(Math.abs(a[i]-b[i])+Math.abs(a[i+1]-b[i+1])+Math.abs(a[i+2]-b[i+2])>32)changed++;
    }
    assert.ok(unique.size>10&&changed>20,JSON.stringify({reason,colors:unique.size,changed,dom,appearance}));
    const comparison=canvas.encodeSync('png');
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'compare-'+reason+'.png'),comparison);
    results.push({file,n,id,reason,parameters,dom,appearance,changed,preview:sha(bytes),output:sha(rendered.bytes),
      combined:sha(comparison),source:sha(source)});
    assert.equal(sha(readFileSync(path)),sha(source));
    d.close();
    await context.toggleMax(false);
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'appearance-comparison.json'),JSON.stringify(results,null,2)+'\n');
  passed('SH-11');
}
