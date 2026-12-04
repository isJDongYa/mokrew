import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-model-details');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-model-details');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,path)=>import(pathToFileURL(join(base,path)).href);
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {readPdfInitialModelSource,snapshotPdfSpecialAnnotation}=await load(runtime,'document/pdfSpecialAnnotationStructure.js');
const {pdfModelExternalMarkup}=await load(runtime,'model3d/pdfModelViewDetails.js');
const {renderPdfInitialModelView}=await load(runtime,'model3d/pdfModelPreview.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const drawing={context:async()=>({createCanvas,DOMMatrix,Image})};
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
const original=join(fixtures,manifest.filename);
const originalBytes=readFileSync(original);
assert.equal(digest(originalBytes),manifest.sha256);
mkdirSync(output,{recursive:true});

async function documentRaster(file,bytes,index) {
    const source=createPdfPreviewDocumentSource(file,bytes,{environmentBonds});
    const preview=await source.createPreviewSnapshot(id=>id,{pageOffset:index,pageLimit:1});
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
    return canvas.toBuffer('image/png');
}

function popplerRaster(file,index) {
    return execFileSync('pdftoppm',['-r','72','-f',String(index+1),'-l',String(index+1),'-singlefile','-png',file],
        {timeout:15000,maxBuffer:8*1024*1024,stdio:['ignore','pipe','pipe']});
}

async function colors(png) {
    const image=await loadImage(png);
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    const {data}=context.getImageData(0,0,image.width,image.height);
    const counts={red:0,green:0,blue:0,purple:0};
    for (let i=0;i<data.length;i+=4) {
        const [r,g,b]=data.subarray(i,i+3);
        if (r>130 && r>g+70 && r>b+60) counts.red++;
        if (g>120 && g>r+65 && g>b+40) counts.green++;
        if (b>130 && b>r+90 && b>g+45) counts.blue++;
        if (b>135 && g<70 && b>r+40) counts.purple++;
    }
    return counts;
}

async function previews(bytes,phase) {
    const model=parsePdfDocumentModel(bytes);
    const results=[];
    const pages=model.getPages();
    for (const index of [0,1]) {
        for (const ref of model.resolve(pages[index].dict.entries.Annots)) {
            if (model.resolve(ref).entries.Subtype.value!=='RichMedia') continue;
            const detail=snapshotPdfSpecialAnnotation(model,ref,'RichMedia');
            const annotationId=`annot:${ref.objectNumber}:${ref.generationNumber}`;
            const source=readPdfInitialModelSource(model,annotationId,detail.assets[0].ref);
            assert.equal(digest(source.bytes),manifest.gltfSha256);
            const preview=await renderPdfInitialModelView(source,drawing,new AbortController().signal);
            const {image,...summary}=preview;
            const png=Buffer.from(image,'base64');
            const ordinal=results.length;
            writeFileSync(join(output,`${phase}-model-${ordinal+1}.png`),png);
            results.push({...summary,pngSha256:digest(png),pixels:await colors(png)});
        }
    }
    return {model,results};
}

const before=await previews(originalBytes,'original');
const [full,cut,angled,measured]=before.results;
assert.ok(full.pixels.red>800 && full.pixels.blue>800,JSON.stringify(full.pixels));
assert.equal(cut.sectionCount,1);
assert.ok(cut.pixels.red<4 && cut.pixels.blue>800 && cut.pixels.green>20,JSON.stringify(cut.pixels));
assert.equal(angled.sectionCount,1);
assert.notEqual(angled.pngSha256,cut.pngSha256);
assert.deepEqual(measured.measurements,['90.0° bay','5.0 m clear','R 3.0 m ring']);
assert.ok(measured.pixels.purple>30 && measured.pixels.green>40);
assert.equal(measured.units.creation.factor,1);
assert.equal(measured.units.user.unit,'cm');
assert.equal(measured.units.user.factor,100);
assert.equal(measured.geospatial.coordinateSystem.epsg,32648);
const matrix=measured.geospatial.projectedMatrix;
for (const {world:[x,y,z],coordinate} of measured.geospatial.controlPoints) {
    assert.deepEqual([0,1,2].map(axis=>matrix[axis]*x+matrix[3+axis]*y+matrix[6+axis]*z+matrix[9+axis]),coordinate);
}
const classicPage=before.model.getPages()[2];
const [,firstNote,secondNote]=before.model.resolve(classicPage.dict.entries.Annots);
const originalNote=ref=>pdfModelExternalMarkup(before.model,before.model.resolve(ref).entries.ExData,classicPage);
assert.equal(originalNote(firstNote).modelMatches,true);
assert.equal(originalNote(firstNote).visibleInInitialView,true);
assert.equal(originalNote(secondNote).modelMatches,true);
assert.equal(originalNote(secondNote).visibleInInitialView,false);

const session=createPdf2DocumentSession(original,originalBytes,{environmentBonds});
const reopenedFile=join(output,'native-3d-details-reopened.pdf');
assert.equal(session.apply({kind:'pdf.setRequirementPenalty',index:0,penalty:65}).changed,true);
assert.equal(session.undo(),true);
assert.equal(session.redo(),true);
const reopened=Buffer.from(session.save());
session.close();
writeFileSync(reopenedFile,reopened);
assert.ok(reopened.subarray(0,originalBytes.length).equals(originalBytes));
const after=await previews(reopened,'reopened');
assert.deepEqual(after.results,before.results);
const requirement=after.model.resolve(after.model.catalog.entries.Requirements)[0];
assert.equal(after.model.resolve(requirement).entries.Penalty,65);
const pages=[];
for (let index=0;index<manifest.pages;index++) {
    const rendered=await documentRaster(original,originalBytes,index);
    const independent=popplerRaster(original,index);
    assert.deepEqual(await documentRaster(reopenedFile,reopened,index),rendered);
    assert.deepEqual(popplerRaster(reopenedFile,index),independent);
    writeFileSync(join(output,`native-page-${index+1}.png`),rendered);
    writeFileSync(join(output,`poppler-page-${index+1}.png`),independent);
    pages.push({page:index+1,nativeSha256:digest(rendered),popplerSha256:digest(independent)});
}
const inspected=await loadImage(join(output,'native-page-3.png'));
const canvas=createCanvas(inspected.width,inspected.height);
const context=canvas.getContext('2d');
context.drawImage(inspected,0,0);
const pixel=(x,y)=>[...context.getImageData(x,inspected.height-y,1,1).data].slice(0,3);
const active= pixel(190,142),inactive=pixel(190,96);
assert.ok(active[1]>active[0]+100,JSON.stringify(active));
assert.ok(inactive.every(value=>value>210),JSON.stringify(inactive));

const measurementAnnotation=before.model.resolve(before.model.getPages()[1].dict.entries.Annots)[0];
const measuringId=`annot:${measurementAnnotation.objectNumber}:${measurementAnnotation.generationNumber}`;
const details=snapshotPdfSpecialAnnotation(before.model,measurementAnnotation,'RichMedia');
const measurementRef=details.controls.view.measurements[0].objectRef;
const edit=createPdf2DocumentSession(original,originalBytes,{environmentBonds});
assert.throws(()=>edit.apply({kind:'pdf.setModelMeasurementCaption',pageNumber:2,annotationId:measuringId,
    measurementRef:'1:0',suffix:'outside the view'}),/unavailable/u);
assert.equal(edit.apply({kind:'pdf.setModelMeasurementCaption',pageNumber:2,annotationId:measuringId,
    measurementRef,suffix:'revised'}).changed,true);
assert.equal(edit.undo(),true);
assert.equal(edit.redo(),true);
const captionReopened=Buffer.from(edit.save());
edit.close();
const captionFile=join(output,'native-3d-caption-reopened.pdf');
writeFileSync(captionFile,captionReopened);
const afterCaption=await previews(captionReopened,'caption');
assert.deepEqual(afterCaption.results.slice(0,3),before.results.slice(0,3));
assert.deepEqual(afterCaption.results[3].measurements,['90.0° revised','5.0 m clear','R 3.0 m ring']);
assert.notEqual(afterCaption.results[3].pngSha256,measured.pngSha256);
for (let index=0;index<manifest.pages;index++) {
    const originalPage=readFileSync(join(output,`native-page-${index+1}.png`));
    const originalIndependent=readFileSync(join(output,`poppler-page-${index+1}.png`));
    assert.deepEqual(await documentRaster(captionFile,captionReopened,index),originalPage);
    assert.deepEqual(popplerRaster(captionFile,index),originalIndependent);
}
assert.deepEqual(readFileSync(original),originalBytes);
writeFileSync(join(output,'results.json'),JSON.stringify({sourceSha256:digest(originalBytes),
    reopenedSha256:digest(reopened),version:'2.0',pages,modelViews:before.results,classicMarkup:{active,inactive},
    changedRequirementPenalty:65,captionEdit:{measurementRef,reopenedSha256:digest(captionReopened),
        newCaption:afterCaption.results[3].measurements[0],visualSha256:afterCaption.results[3].pngSha256}},null,2)+'\n');
console.log('Verified four live 3D views and three printed-page renders before and after native AST save.');
