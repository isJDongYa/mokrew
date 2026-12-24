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
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as resultsRoot, sha as digest } from './support/runtime.mjs';
import { original as registered, archive } from './support/arlington-fixtures.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const qpdf=process.env.MOKREW_TEST_QPDF??packageFile('sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_TEST_PDFTOPPM??'pdftoppm';
const {create}=await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {effectivePdfVersion}=await installed('document/dist/pdf/document/pdfVersion.js');
const {createPdfIncrementalUpdate}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {readPdfInitialModelSource}=await engine('document/pdfSpecialAnnotationStructure');
const {inspectPdfAnnotationAppearances}=await engine('document/pdfAnnotationAppearanceRegistry');
const {u3dPreviewGeometry}=await engine('model3d/pdfU3dGeometry');
const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
const groups = ['arlington-classic-3d', 'arlington-classic-3d-inspection', 'arlington-classic-3d-animation',
  'arlington-classic-3d-georeference', 'arlington-classic-3d-storage'];
for (const group of groups) await verifyGroup(group);

async function verifyGroup(group) {
  const { samples } = JSON.parse(registered(group, 'manifest.json'));
  const fixtures = archive(group, ...samples.map(record => record.filename));
  const output = join(resultsRoot, group);
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
  const signal=new AbortController().signal;
  const reviewKeys=['AS','C','StructParent','OC','AF','ca','CA','BM','GEO'];
  mkdirSync(output,{recursive:true});

  function independentShape(model) {
    const obj=registered(group,model.obj??model.file.replace(/\.u3d$/u,'.ifx.obj')).toString('utf8').split('\n');
    const vertex=obj.filter(line=>line.startsWith('v ')).map(line=>line.split(' ').slice(1).map(Number));
    const faces=obj.filter(line=>line.startsWith('f ')).map(line=>line.split(' ').slice(1).map(Number));
    assert.equal(vertex.length,4);
    assert.equal(faces.length,4);
    return {vertex,faces};
  }

  async function modelBounds(preview,reference,sample) {
    const image=await loadImage(Buffer.from(preview.image,'base64'));
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    const pixels=context.getImageData(0,0,image.width,image.height).data;
    const bounds=[image.width,image.height,0,0];
    let ink=0;
    for (let y=0;y<image.height;y++) for (let x=0;x<image.width;x++) {
      const offset=(y*image.width+x)*4;
      if (!(pixels[offset]<70 && pixels[offset+2]>pixels[offset]+25)) continue;
      bounds[0]=Math.min(bounds[0],x);
      bounds[1]=Math.min(bounds[1],y);
      bounds[2]=Math.max(bounds[2],x);
      bounds[3]=Math.max(bounds[3],y);
      ink++;
    }
    if (sample.nodeOverride?.visible===false) {
      assert.equal(ink,0);
      assert.deepEqual([...context.getImageData(100,100,1,1).data],[237,245,250,255]);
      return {ink};
    }
    const [boxWidth,boxHeight]=sample.review ? [264,158] : [252,148];
    const scale=30*Math.min(640/boxWidth,430/boxHeight);
    const x=reference.vertex.map(point=>image.width/2+(point[0]-2)*scale);
    const y=reference.vertex.map(point=>image.height/2-(point[1]-.6)*scale);
    const expected=[Math.min(...x),Math.min(...y),Math.max(...x),Math.max(...y)];
    assert.ok(ink>10_000,JSON.stringify({ink,bounds}));
    // The opaque-pixel threshold can round a sharp, antialiased corner inward.
    bounds.forEach((value,index)=>assert.ok(Math.abs(value-expected[index])<=4,JSON.stringify({bounds,expected})));
    if (sample.lighting==='Headlamp') {
      const corner=reference.faces[0].map(index=>reference.vertex[index-1]);
      const centroid=axis=>corner.reduce((sum,point)=>sum+point[axis]/3,0);
      const interior=context.getImageData(Math.floor(image.width/2+(centroid(0)-2)*scale),
        Math.floor(image.height/2-(centroid(1)-.6)*scale),1,1).data;
      assert.deepEqual([...interior],[23,78,135,255]);
    }
    return {ink,bounds,expected};
  }

  async function inspectAnimation(sample,id,annotation,assetRef,graph,reference) {
    const {mode,playCount,speed}=sample.animation;
    const cycle=mode==='Linear' ? 2/speed : 2*Math.PI/speed;
    const cases=mode==='Linear'
      ? [[0,0,false],[cycle/4,.5,false],[cycle*3/4,1.5,false],[cycle*1.25,.5,false],[cycle*2.1,2,true]]
      : [[0,0,false],[cycle/6,.5,false],[cycle/3,1.5,false],[cycle/2,2,false],[cycle*5/6,.5,false],[cycle*1.1,0,true]];
    assert.deepEqual(graph.animation,{...sample.animation,index:0});
    const proof=JSON.parse(registered(group,'motion-render-proof.json'));
    const frames=[];
    for (const [elapsed,modelTime,finished] of cases) {
      const preview=await driver.project(id,{view:'model-preview',annotationId:annotation.id,assetRef,modelElapsed:elapsed},signal);
      assert.equal(preview.format,'U3D');
      assert.equal(preview.animation?.mode,mode);
      assert.equal(preview.animation?.speed,speed);
      assert.ok(Math.abs(preview.animation.modelTime-modelTime)<1e-8);
      assert.equal(preview.animation.finished,finished);
      assert.ok(Math.abs(preview.animation.duration-cycle*playCount)<1e-8);
      const translation=proof.find(frame=>frame.seconds===modelTime).translation;
      const vertex=reference.vertex.map(point=>point.map((value,axis)=>value+translation[axis]));
      const rendered=await modelBounds(preview,{...reference,vertex},sample);
      const png=Buffer.from(preview.image,'base64');
      writeFileSync(join(output,id+'-motion-'+frames.length+'.png'),png);
      frames.push({elapsed,modelTime,finished,...rendered,sha256:hash(png)});
    }
    assert.ok(new Set(frames.map(frame=>frame.sha256)).size>=3);
    return frames;
  }

  const refText=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
  const name=value=>({kind:'name',value});
  const dict=entries=>({kind:'dict',entries});
  const popplerPage=file=>execFileSync(poppler,['-r','72','-singlefile','-png',file]);
  const projectCase=(id,extra={})=>driver.project(id,{page:1,...extra},signal);

  async function renderReviewProjection(preview) {
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,
      browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}},scale:1});
    return canvas.toBuffer('image/png');
  }

  async function reviewPixel(bytes,values,label,point=[111,148]) {
    const image=await loadImage(bytes);
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    const x=Math.floor(point[0]/360*image.width);
    const y=Math.floor((1-point[1]/285)*image.height);
    const rgb=[...context.getImageData(x,y,1,1).data].slice(0,3);
    const expected=values.map(color=>color.map(value=>Math.round(value*255)));
    assert.ok(expected.some(color=>rgb.every((value,index)=>Math.abs(value-color[index])<=2)),JSON.stringify({label,point,rgb,expected}));
    return rgb;
  }

  async function inspectGeoReview({sample,file,id,model,annotationRef,annotation,projection,graph,preview}) {
    const {review}=sample;
    const raw=model.resolve(annotationRef).entries;
    const page=model.getPages()[0];
    const {AS,AP,StructParent,OC,AF,GEO}=raw;
    const optional=model.resolve(model.catalog.entries.OCProperties).entries;
    const layerKey='ocg:'+refText(OC);
    assert.equal(AS.value,'Poster');
    const appearances=model.resolve(model.resolve(AP).entries.N).entries;
    assert.deepEqual(Object.keys(appearances).sort(),['Alternate','Poster']);
    assert.deepEqual([raw.C,raw.ca,raw.CA,raw.BM.value],[[1,0,1],.21,.46,'Multiply']);
    assert.equal(annotation.appearanceState,'Poster');
    assert.deepEqual(annotation.color,[1,0,1]);
    assert.equal(annotation.opacity,.46);
    const registry=inspectPdfAnnotationAppearances(model).entries.find(item=>item.id===annotation.id);
    assert.equal(registry.appearances.N.state,'Poster');
    assert.equal(registry.use,'authored');
    assert.equal(annotation.optionalContentRef,refText(OC));
    assert.ok(model.resolve(optional.OCGs).some(layer=>refText(layer)===refText(OC)));
    assert.equal(projection.layerVisibility[layerKey],true);
    assert.equal(annotation.structParent,StructParent);
    const parent=projection.logicalStructure.parentTree.entries.find(item=>item.key===StructParent);
    assert.equal(parent.elementRefs.length,1);
    const structure=projection.logicalStructure.elements.find(item=>item.ref===parent.elementRefs[0]);
    assert.deepEqual(structure.kids,[{kind:'object',ref:refText(annotationRef),pageRef:refText(page.pageRef)}]);
    assert.equal(structure.type,'Figure');

    const spec=model.resolve(model.resolve(AF)[0]);
    assert.equal(spec.entries.AFRelationship.value,'Supplement');
    const attachment=projection.attachments.find(item=>item.filename===spec.entries.UF);
    assert.equal(attachment.association,'Supplement');
    assert.deepEqual(attachment.associations,[{scope:'object',ownerRef:refText(annotationRef),ownerType:'Annot',ownerSubtype:'3D'}]);
    const payload=await driver.asset(id,attachment.resourceId);
    assert.equal(payload.mimeType,'text/plain');
    assert.equal(Buffer.from(payload.bytes).toString('utf8'),review.attachment);
    assert.ok(model.resolve(model.catalog.entries.Requirements).some(ref=>model.resolve(ref).entries.S.value==='Geospatial3D'));
    const measure=model.resolve(GEO).entries;
    assert.deepEqual(measure.LPTS,review.world.flat());
    assert.deepEqual(measure.GPTS,review.coordinates.flat());
    assert.equal(model.resolve(measure.GCS).entries.EPSG,4326);
    const controlPoints=review.world.map((world,index)=>({world,coordinate:review.coordinates[index]}));
    const expectedGeo={coordinateSystem:{type:'GEOGCS',epsg:4326},controlPoints,displayUnits:['M','SQM','DEG']};
    assert.deepEqual(annotation.specialized.geospatial,expectedGeo);
    assert.deepEqual(graph.geospatial,expectedGeo);
    assert.deepEqual(preview.geospatial,expectedGeo);
    assert.equal(controlPoints[3].coordinate[2]-controlPoints[0].coordinate[2],3);

    const echo=await renderReviewProjection(projection);
    const independent=popplerPage(file);
    const renderWithLayerDisabled=await projectCase(id,{layerVisibility:{[layerKey]:false}});
    assert.equal(renderWithLayerDisabled.layerVisibility[layerKey],false);
    assert.ok(!renderWithLayerDisabled.pages[0].annotations.some(item=>item.id===annotation.id));
    const echoHidden=await renderReviewProjection(renderWithLayerDisabled);

    // Test-only PDF variants exercise authored state selection and optional-content defaults in an independent viewer.
    const variants={
      alternate:[annotationRef,dict({...raw,AS:name('Alternate')})],
      hidden:[model.trailer.entries.Root,dict({...model.catalog.entries,
        OCProperties:dict({...optional,D:dict({...model.resolve(optional.D).entries,BaseState:name('OFF')})})})],
      color:[annotationRef,dict({...raw,C:[0,1,0]})],
      nonstrokingOpacity:[annotationRef,dict({...raw,ca:.96})],
      strokingOpacity:[annotationRef,dict({...raw,CA:.03})],
      blend:[annotationRef,dict({...raw,BM:name('Normal')})],
    };
    const multiply=color=>color.map((channel,index)=>channel*review.background[index]);
    const checks={poster:{echo:hash(echo),poppler:hash(independent),
      pixels:[await reviewPixel(echo,[multiply(review.poster)],id+' Native Multiply poster'),
        await reviewPixel(independent,[review.poster,multiply(review.poster)],id+' Poppler poster')]}};
    await reviewPixel(echo,[review.background],id+' unpainted background',[27,148]);
    await reviewPixel(independent,[review.background],id+' Poppler unpainted background',[27,148]);
    for (const [label,[ref,value]] of Object.entries(variants)) {
      const variantId=id+'-'+label;
      const testPath=join(output,variantId+'.pdf');
      const bytes=createPdfIncrementalUpdate(model,{objects:[{ref,value}]});
      writeFileSync(testPath,bytes);
      execFileSync(qpdf,['--check',testPath]);
      await driver.open({id:variantId,name:sample.filename,bytes,history:[],cursor:0,cleanCursor:0});
      try {
        const variant=await projectCase(variantId);
        const variantEcho=await renderReviewProjection(variant);
        const variantPoppler=popplerPage(testPath);
        if (label==='alternate' || label==='hidden' || label==='blend') {
          const echoColor=label==='alternate' ? multiply(review.alternate) : label==='hidden' ? review.background : review.poster;
          const popplerColors=label==='alternate' ? [review.alternate,echoColor] : [echoColor];
          const pixels=[await reviewPixel(variantEcho,[echoColor],variantId+' Native'),
            await reviewPixel(variantPoppler,popplerColors,variantId+' Poppler')];
          assert.notDeepEqual(variantEcho,echo);
          if (label!=='blend') assert.notDeepEqual(variantPoppler,independent);
          if (label==='hidden') assert.deepEqual(variantEcho,echoHidden);
          if (label==='alternate') assert.equal(variant.pages[0].annotations.find(item=>item.id===annotation.id).appearanceState,'Alternate');
          checks[label]={echo:hash(variantEcho),poppler:hash(variantPoppler),pixels};
          writeFileSync(join(output,variantId+'-echo.png'),variantEcho);
          writeFileSync(join(output,variantId+'-poppler.png'),variantPoppler);
        } else {
          // Table 166 excludes these dictionary-level values when an AP supplies the actual paint.
          assert.deepEqual(variantEcho,echo,label);
          assert.deepEqual(variantPoppler,independent,label);
          checks[label]={echo:hash(variantEcho),poppler:hash(variantPoppler),authoredAppearanceUnaffected:true};
        }
      } finally { driver.close(variantId); }
    }
    return {raw:Object.fromEntries(reviewKeys.map(key=>[key,raw[key]])),proof:{checks,geospatial:expectedGeo,
      attachmentSha256:hash(payload.bytes),structureRef:structure.ref,optionalContent:layerKey}};
  }

  async function inspect(sample,file,id,expected,reference) {
    execFileSync(qpdf,['--check',file]);
    const bytes=readFileSync(file);
    const model=parsePdfDocumentModel(bytes);
    assert.equal(effectivePdfVersion(model),sample.version);
    const annotationRef=model.resolve(model.getPages()[0].dict.entries.Annots)[0];
    const annot=model.resolve(annotationRef);
    const activate=model.resolve(annot.entries['3DA']);
    const stream=model.resolve(annot.entries['3DD']);
    assert.deepEqual([activate.entries.Style.value,model.resolve(activate.entries.Window).entries.Type.value],
      [expected,'RichMediaWindow']);
    if (sample.animation) {
      const animation=model.resolve(stream.dict.entries.AN).entries;
      assert.deepEqual([animation.Type.value,animation.Subtype.value,animation.PC,animation.TM],
        ['3DAnimationStyle',sample.animation.mode,sample.animation.playCount,sample.animation.speed]);
    }
    if (sample.predictor) {
      assert.equal(stream.dict.entries[sample.external ? 'FDecodeParms' : 'DecodeParms'].entries.Predictor,12);
      assert.equal(stream.dict.entries.DL,sample.model.bytes);
    }
    if (sample.external) {
      assert.equal(stream.dict.entries.FFilter.value,'FlateDecode');
      assert.equal(model.resolve(stream.dict.entries.F).entries.F,'gauge-compressed.bin');
      assert.equal(stream.data.toString('latin1'),'Inactive inline byte sequence');
    }
    await driver.open({id,name:sample.filename,bytes,history:[],cursor:0,cleanCursor:0});
    const current=await driver.project(id,{page:1});
    const annotation=current.annotationIndex.find(item=>item.subtype==='3D');
    assert.equal(annotation.specialized.controls.placementEditable,true);
    assert.equal(annotation.specialized.controls.style,expected);
    const assetRef=annotation.specialized.asset.ref;
    const graph=readPdfInitialModelSource(model,annotation.id,assetRef);
    assert.equal(hash(graph.bytes),sample.model.sha256);
    const node=sample.nodeOverride;
    if (node) assert.deepEqual(graph.view.nodes,[node]);
    if (sample.lighting) assert.equal(graph.view.lightingScheme,sample.lighting);
    const parsed=u3dPreviewGeometry(graph.bytes,signal,graph.view.nodes);
    assert.equal(parsed.primitives.length,node?.visible===false ? 0 : reference.faces.length);
    const translation=node?.transform?.slice(9)??[0,0,0];
    const vertex=reference.vertex.map(point=>point.map((value,axis)=>value+translation[axis]));
    for (const [index,face] of parsed.primitives.entries()) {
      const points=reference.faces[index].map(index=>vertex[index-1]);
      face.points.forEach((point,corner)=>point.forEach((value,axis)=>
        assert.ok(Math.abs(value-points[corner][axis])<1e-6,JSON.stringify({point,expected:points[corner]}))));
    }
    const preview=await driver.project(id,{view:'model-preview',annotationId:annotation.id,assetRef},signal);
    assert.deepEqual([preview.format,preview.projection,preview.name],['U3D','O','Gauge inspection']);
    assert.equal(preview.renderedPrimitives,node?.visible===false ? 0 : sample.model.visibility===1 ? 1 : 4);
    const art=await modelBounds(preview,{...reference,vertex},sample);
    const actual=Buffer.from(preview.image,'base64');
    const poster=popplerPage(file);
    const appPage=Buffer.from((await driver.render(id,1,signal)).bytes);
    for (const [label,content] of [['model',actual],['poppler',poster],['page',appPage]]) {
      writeFileSync(join(output,id+'-'+label+'.png'),content);
    }
    const frames=sample.animation ? await inspectAnimation(sample,id,annotation,assetRef,graph,reference) : undefined;
    const review=sample.review ? await inspectGeoReview({sample,file,id,model,annotationRef,annotation,projection:current,graph,preview}) : undefined;
    return {annotation,assetRef,style:expected,art,frames,review,modelHash:hash(actual),posterHash:hash(poster),appPageHash:hash(appPage),
      pages:model.getPages().length};
  }

  const results=[];
  try {
    for (const sample of samples) {
      const source=join(fixtures,sample.filename);
      const bytes=readFileSync(source);
      assert.equal(hash(bytes),sample.sha256);
      const reference=independentShape(sample.model);
      const stem=sample.filename.replace(/\.pdf$/u,'');
      const originalId=stem+'-original';
      const before=await inspect(sample,source,originalId,sample.style,reference);
      const target={annotationId:before.annotation.id,pageNumber:1};
      const node=sample.nodeOverride;
      const animation=sample.animation;
      const style=node || animation ? sample.style : sample.style==='Windowed' ? 'Embedded' : 'Windowed';
      const command=animation
        ? {operation:'setModelAnimationSpeed',...target,speed:animation.speed*2}
        : node
        ? {operation:'setClassic3dNodeVisibility',...target,nodeName:node.name,visible:!node.visible}
        : {operation:'setClassic3dPlacement',...target,style};
      driver.apply(originalId,command);
      assert.equal(driver.undo(originalId),true);
      assert.equal(driver.redo(originalId),true);
      const saved=Buffer.from(await driver.serialize(originalId,false));
      assert.deepEqual(saved.subarray(0,bytes.length),bytes);
      const reopened=join(output,stem+'-ast-reopened.pdf');
      writeFileSync(reopened,saved);
      const next=animation ? {...sample,animation:{...animation,speed:command.speed}}
        : node ? {...sample,nodeOverride:{...node,visible:!node.visible}} : sample;
      const after=await inspect(next,reopened,stem+'-reopened',style,reference);
      assert.equal(before.assetRef,after.assetRef);
      if (node) assert.notEqual(before.modelHash,after.modelHash);
      else assert.equal(before.modelHash,after.modelHash);
      if (animation) {
        assert.equal(after.frames[1].elapsed,before.frames[1].elapsed/2);
        assert.deepEqual(after.frames.map(frame=>frame.sha256),before.frames.map(frame=>frame.sha256));
      }
      assert.equal(before.posterHash,after.posterHash);
      assert.equal(before.appPageHash,after.appPageHash);
      assert.equal(before.pages,after.pages);
      if (before.review) {
        assert.deepEqual(after.review.raw,before.review.raw);
        assert.deepEqual(after.review.proof,before.review.proof);
        writeFileSync(join(output,'geospatial-review-evidence.json'),JSON.stringify({sourceSha256:hash(bytes),reopenedSha256:hash(saved),
          verifiedKeys:reviewKeys,source:before.review.proof,reopened:after.review.proof,
          authoredAppearanceIgnores:['C','ca','CA'],outerAppearanceComposite:'BM',
          normativeReferences:['ISO 32000-2:2020 Tables 166, 269 and 309',
            'https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#1255-appearance-streams'],
        },null,2)+'\n');
      }
      results.push({status:'verified',source,sourceSha256:sample.sha256,reopened,reopenedSha256:hash(saved),version:sample.version,
        pages:before.pages,renderers:['echo','poppler','Intel IFX geometry',animation ? 'Independent motion raster' : 'Blender recorded independent render'],edit:command.operation,
        sourceRender:{style:before.style,geometry:before.art,frames:before.frames,poster:before.posterHash,geospatialReview:before.review?.proof},
        reopenedRender:{style:after.style,geometry:after.art,frames:after.frames,poster:after.posterHash,geospatialReview:after.review?.proof}});
      driver.close(originalId);
    }
    const lock=buildId();
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:lock,files:results.length,verified:results.length,unverified:0},
      results},null,2)+'\n');
    console.log(`Verified ${results.length} classic U3D files, active geometry, and native AST changes after reopen.`);
  } finally {
    await driver.release();
  }
}
