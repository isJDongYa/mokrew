import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {inflateSync} from 'node:zlib';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-dct-cmyk');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-dct-cmyk');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const shared=join(tree,'node_modules/@mokrew/document/dist/canvas');
const load=(file,base=runtime)=>import(pathToFileURL(join(base,file)).href);
const {decodePdfDctData}=await load('codec/pdfDct.js');
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',shared);
const {replacePdfImageUrls}=await load('images.js',shared);
const require=createRequire(join(runtime,'pdfEngine.js'));
const {createCanvas,DOMMatrix,Image,ImageData,Path2D,loadImage}=require('@napi-rs/canvas');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const libjpeg=process.env.MOKREW_CMYK_JPEG_WITNESS;
assert.ok(libjpeg,'Set MOKREW_CMYK_JPEG_WITNESS to the compiled libjpeg-turbo witness program');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
mkdirSync(output,{recursive:true});

function checkGraph(model,updated) {
    assert.equal(model.header.version,manifest.version);
    assert.equal(model.getPages().length,1);
    const resources=model.getPages()[0].resources.entries;
    const xObjects=model.resolve(resources.XObject).entries;
    if (updated) {
        const states=model.resolve(resources.ExtGState).entries;
        assert.equal(model.resolve(states.EchoInkImageAlpha500000).entries.ca,.5);
    }
    return manifest.records.map(item=>{
        const {id,parameter,cmyk,adobe}=item;
        const jpeg=model.resolve(xObjects[id]),control=model.resolve(xObjects[id+'Control']);
        assert.equal(jpeg.dict.entries.ColorSpace.value,'DeviceCMYK');
        assert.equal(control.dict.entries.ColorSpace.value,'DeviceCMYK');
        assert.equal(jpeg.dict.entries.Filter.value,'DCTDecode');
        assert.equal(control.dict.entries.Filter.value,'FlateDecode');
        assert.equal(model.resolve(jpeg.dict.entries.DecodeParms)?.entries.ColorTransform,parameter);
        assert.equal(sha(jpeg.data),item.jpegSha256);
        assert.equal(jpeg.data.indexOf('Adobe'),adobe===undefined?-1:6);
        if (adobe!==undefined) assert.equal(jpeg.data[17],adobe);
        const provided=inflateSync(control.data);
        const independent=execFileSync(libjpeg,['decode',adobe===undefined?(cmyk?'0':'1'):'-1'],{input:jpeg.data});
        assert.deepEqual(independent,provided);
        assert.equal(sha(independent),item.rawSha256);
        assert.deepEqual(decodePdfDctData(jpeg.data,32*32*4,parameter),independent,id);
        if (id==='Ycck'||id==='Raw') {
            assert.notDeepEqual(decodePdfDctData(jpeg.data,32*32*4,1-parameter),independent,id+' opposite transform');
        }
        return {id,decodedCmyk:sha(independent),originalJpeg:sha(jpeg.data)};
    });
}

async function echo(file,bytes) {
    const document=createPdfPreviewDocumentSource(file,bytes,{environmentBonds});
    const snapshot=await document.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageLimit:1});
    const seen=new Set();
    const page=await replacePdfImageUrls(snapshot.pages[0],async id=>{
        const resource=await document.readImageResourceBuffer(id);
        const name=resource.source.name;
        const authored=manifest.records.find(item=>item.id===name);
        if (authored) {
            const original=await document.readOriginalImageResourceBuffer(id);
            assert.equal(original.mimeType,'image/jpeg');
            assert.equal(sha(original.buffer),authored.jpegSha256);
        }
        assert.equal(resource.mimeType,'image/png');
        seen.add(name);
        return 'data:'+resource.mimeType+';base64,'+resource.buffer.toString('base64');
    });
    assert.equal(seen.size,2*manifest.records.length);
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,browserRuntime});
    return {page,canvas,bytes:canvas.toBuffer('image/png')};
}

async function independentPdf(file) {
    const bytes=execFileSync(poppler,['-r','72','-singlefile','-png',file]);
    const image=await loadImage(bytes),canvas=createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return {canvas,bytes};
}

function checkPixels(canvas) {
    const context=canvas.getContext('2d');
    const pixel=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data].slice(0,3);
    return manifest.records.map(({id,x,jpegY,controlY})=>{
        const colors=[[20,48],[60,48],[20,16],[60,16]].map(([dx,dy])=>{
            const jpeg=pixel(x+dx,jpegY+dy),control=pixel(x+dx,controlY+dy);
            assert.deepEqual(jpeg,control,id);
            return jpeg;
        });
        assert.equal(new Set(colors.map(color=>color.join(','))).size,4);
        return {id,colors};
    });
}

async function inspect(path,bytes,label,updated=false) {
    execFileSync(qpdf,['--check',path]);
    const streams=checkGraph(parsePdfDocumentModel(bytes),updated);
    const native=await echo(path,bytes);
    const independent=await independentPdf(path);
    writeFileSync(join(output,label+'-echo.png'),native.bytes);
    writeFileSync(join(output,label+'-poppler.png'),independent.bytes);
    const pixels={echo:checkPixels(native.canvas),poppler:checkPixels(independent.canvas)};
    const renders={echo:sha(native.bytes),poppler:sha(independent.bytes)};
    const edits=['Ycck','YcckControl'].map(name=>{
        const image=native.page.images.find(item=>item.name===name);
        assert.ok(image?.editTarget);
        return {kind:'pdf.setImageOpacity',pageNumber:1,imageName:name,target:image.editTarget,opacity:.5};
    });
    return {streams,pixels,renders,edits};
}

function checkEdit(before,after) {
    const distance=(color,background)=>color.reduce((sum,value,index)=>sum+Math.abs(value-background[index]),0);
    assert.deepEqual(after.streams,before.streams);
    for (const renderer of Object.keys(before.renders)) {
        assert.notEqual(after.renders[renderer],before.renders[renderer]);
        for (const [index,swatch] of before.pixels[renderer].entries()) {
            const changed=after.pixels[renderer][index];
            if (swatch.id==='Ycck') {
                swatch.colors.forEach((oldColor,index)=>{
                    assert.ok(distance(changed.colors[index],manifest.background)<.75*distance(oldColor,manifest.background));
                });
            } else assert.deepEqual(changed,swatch);
        }
    }
}

const source=join(fixtures,manifest.filename),input=readFileSync(source);
assert.equal(sha(input),manifest.sha256);
const {edits,...sourceRender}=await inspect(source,input,'original');
const session=createPdf2DocumentSession(source,input,{environmentBonds});
for (const command of edits) assert.equal(session.apply(command).changed,true);
assert.equal(session.undo(),true);
assert.equal(session.redo(),true);
const saved=Buffer.from(session.save());
session.close();
const reopened=join(output,'reopened-'+manifest.filename);
writeFileSync(reopened,saved);
const {edits:repeat,...reopenedRender}=await inspect(reopened,readFileSync(reopened),'native-saved',true);
assert.equal(repeat.length,edits.length);
checkEdit(sourceRender,reopenedRender);
assert.deepEqual(readFileSync(source),input);
const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1'?readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
const result={status:'verified',source,sourceSha256:sha(input),reopened,reopenedSha256:sha(saved),version:manifest.version,pages:1,
    command:'pdf.setImageOpacity',sourceRender,reopenedRender,renderers:['echo','poppler'],colorDecoder:'libjpeg-turbo 3.1.4'};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results:[result]},null,2)+'\n');
console.log('Verified five four-component JPEG cases against libjpeg samples, Poppler rasterization and native save/reopen.');
