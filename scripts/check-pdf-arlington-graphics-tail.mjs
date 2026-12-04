import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-graphics');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-graphics-tail');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,file)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {effectivePdfVersion}=await load(native,'document/pdfDocumentHeader.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load(native,'pdfEngine.js');
const {readPdfInitialModelSource,snapshotPdfSpecialAnnotation}=await load(native,'document/pdfSpecialAnnotationStructure.js');
const {renderPdfInitialModelView}=await load(native,'model3d/pdfModelPreview.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const drawing={context:async()=>({createCanvas,DOMMatrix,Image})};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
mkdirSync(output,{recursive:true});

function source(index) {
    const {filename,sha256,version}=manifest[index];
    const path=join(fixtures,filename);
    const bytes=readFileSync(path);
    assert.equal(sha(bytes),sha256);
    const model=parsePdfDocumentModel(bytes);
    assert.equal(effectivePdfVersion(model),version);
    return {path,bytes,model,manifest:manifest[index]};
}

async function renderPage(path,bytes) {
    const reader=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
    const preview=await reader.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
    return canvas.toBuffer('image/png');
}

function renderPoppler(path) {
    return execFileSync(poppler,['-r','72','-singlefile','-png',path],
        {timeout:15000,maxBuffer:8*1024*1024,stdio:['ignore','pipe','pipe']});
}

function reopen(original,artifact,command) {
    const session=createPdf2DocumentSession(original.path,original.bytes,{environmentBonds});
    assert.equal(session.apply(command).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const bytes=Buffer.from(session.save());
    session.close();
    const path=join(output,artifact);
    writeFileSync(path,bytes);
    execFileSync(qpdf,['--check',original.path]);
    execFileSync(qpdf,['--check',path]);
    const model=parsePdfDocumentModel(readFileSync(path));
    assert.equal(effectivePdfVersion(model),original.manifest.version);
    return {path,bytes,model};
}

function animationSource(model,index) {
    const ref=model.resolve(model.getPages()[0].dict.entries.Annots)[index];
    const annotationId=`annot:${ref.objectNumber}:${ref.generationNumber}`;
    const details=snapshotPdfSpecialAnnotation(model,ref,'RichMedia');
    const selected=readPdfInitialModelSource(model,annotationId,details.assets[0].ref);
    assert.equal(sha(selected.bytes),manifest[0].assetSha256);
    return {annotationId,selected};
}

async function decodedRaster(bytes) {
    const image=await loadImage(bytes);
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    return {canvas,context};
}

async function positions(bytes) {
    const {canvas,context}=await decodedRaster(bytes);
    const {data}=context.getImageData(0,0,canvas.width,canvas.height);
    const red={count:0,cumulativeX:0}, blue={count:0,cumulativeX:0};
    for (let i=0;i<data.length;i+=4) {
        const [r,g,b]=data.subarray(i,i+3);
        const target=r>145 && r>g+70 && r>b+70?red:b>145 && b>r+70 && b>g+70?blue:undefined;
        if (!target) continue;
        target.count++;
        target.cumulativeX+=(i/4)%canvas.width;
    }
    assert.ok(red.count>100 && blue.count>100,JSON.stringify({red,blue}));
    return {redX:red.cumulativeX/red.count,redCount:red.count,blueX:blue.cumulativeX/blue.count,blueCount:blue.count};
}

async function frame(model,index,elapsed,label) {
    const {selected}=animationSource(model,index);
    const {image,animation}=await renderPdfInitialModelView(selected,drawing,new AbortController().signal,elapsed);
    const png=Buffer.from(image,'base64');
    if (label) writeFileSync(join(output,label+'.png'),png);
    return {animation,pngSha256:sha(png),...await positions(png)};
}

async function checkPage(original,reopened,label) {
    assert.deepEqual(readFileSync(original.path),original.bytes);
    const native=await renderPage(original.path,original.bytes), independent=renderPoppler(original.path);
    assert.deepEqual(await renderPage(reopened.path,reopened.bytes),native);
    assert.deepEqual(renderPoppler(reopened.path),independent);
    writeFileSync(join(output,label+'-mokrew.png'),native);
    writeFileSync(join(output,label+'-poppler.png'),independent);
    return {native,independent};
}

const animated=source(0), {annotationId}=animationSource(animated.model,0);
const opening=await frame(animated.model,0,0,'crane-start');
const moving=await frame(animated.model,0,.25,'crane-mid-first');
const middle=await frame(animated.model,0,.5,'crane-center');
const secondCycle=await frame(animated.model,0,1.25);
const done=await frame(animated.model,0,2,'crane-finish');
assert.equal(opening.animation.index,1);
assert.deepEqual([opening.animation.modelTime,moving.animation.modelTime,middle.animation.modelTime,done.animation.modelTime],[0,.5,1,2]);
assert.equal(opening.animation.duration,2);
assert.equal(done.animation.finished,true);
assert.equal(moving.pngSha256,secondCycle.pngSha256);
assert.ok(opening.redX+35<moving.redX && moving.redX+35<middle.redX && middle.redX+55<done.redX,
    JSON.stringify({opening,moving,middle,done}));
assert.ok(moving.redCount>opening.redCount*1.25 && middle.redCount>moving.redCount*1.25);
assert.equal(moving.blueX,opening.blueX);
assert.notEqual(middle.blueX,moving.blueX);
const oscillating=await frame(animated.model,1,Math.PI/2,'crane-oscillating-end');
const returned=await frame(animated.model,1,Math.PI,'crane-oscillating-return');
assert.equal(oscillating.animation.modelTime,2);
assert.equal(returned.animation.modelTime,0);
assert.equal(oscillating.pngSha256,done.pngSha256);
assert.equal(returned.pngSha256,opening.pngSha256);
const still=await frame(animated.model,2,3.5);
assert.equal(still.animation,undefined);
assert.equal(still.pngSha256,opening.pngSha256);
const speed=reopen(animated,'crane-native-speed-reopened.pdf',{kind:'pdf.setModelAnimationSpeed',pageNumber:1,annotationId,speed:.5});
const revised=await frame(speed.model,0,.5,'crane-reopened-slower');
assert.equal(revised.animation.speed,.5);
assert.equal(revised.animation.duration,8);
assert.equal(revised.animation.modelTime,.25);
assert.ok(revised.redX>opening.redX+15 && revised.redX<moving.redX-15);
assert.deepEqual(await frame(speed.model,1,Math.PI),returned);
const modelPage=await checkPage(animated,speed,'crane-poster');

const print=source(1);
const printEdit=reopen(print,'routing-card-native-reopened.pdf',{kind:'pdf.setMetadata',values:{Title:'Verified print routing card'}});
function postScriptPayload(model) {
    const resources=model.getPages()[0].resources.entries;
    const graphics=model.resolve(resources.XObject).entries;
    const form=model.resolve(graphics.PlateRoute);
    assert.equal(form.dict.entries.Subtype.value,'Form');
    assert.equal(form.dict.entries.Subtype2.value,'PS');
    assert.equal(form.dict.entries.FormType,1);
    assert.deepEqual(form.dict.entries.BBox,[0,0,0,0]);
    assert.deepEqual(form.dict.entries.Matrix,[1,0,0,1,0,0]);
    assert.equal(form.data.length,0);
    assert.equal(form.dict.entries.PS.kind,'ref');
    return model.resolve(form.dict.entries.PS).data;
}
assert.equal(sha(postScriptPayload(print.model)),manifest[1].assetSha256);
assert.equal(sha(postScriptPayload(printEdit.model)),manifest[1].assetSha256);
const printPage=await checkPage(print,printEdit,'routing-card');
for (const png of Object.values(printPage)) {
    const {canvas,context}=await decodedRaster(png);
    const pixel=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data].slice(0,3);
    assert.ok(pixel(93,120).every(value=>value>235));
    const [r,g,b]=pixel(410,120);
    assert.ok(g>r+85 && b>r+65);
}
const report={
    richMediaAnimation:{opening,moving,middle,done,oscillating,returned,still,revised,reopenedSha256:sha(speed.bytes),
        nativePoster:sha(modelPage.native),popplerPoster:sha(modelPage.independent)},
    postScriptPassthrough:{reopenedSha256:sha(printEdit.bytes),payloadSha256:manifest[1].assetSha256,
        nativePage:sha(printPage.native),popplerPage:sha(printPage.independent)},
};
writeFileSync(join(output,'results.json'),JSON.stringify(report,null,2)+'\n');
console.log('Verified rendered glTF animation frames and native speed edit, plus inert PDF 1.2 PostScript fallback.');
