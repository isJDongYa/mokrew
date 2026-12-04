import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,ImageData,Path2D,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-dct-color-transform');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-dct-color-transform');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const shared=join(tree,'node_modules/@mokrew/document/dist/canvas');
const load=(file,base=runtime)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',shared);
const {replacePdfImageUrls}=await load('images.js',shared);
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
mkdirSync(output,{recursive:true});

function checkGraph(model,record) {
    assert.equal(model.header.version,record.version);
    assert.equal(model.getPages().length,1);
    const resources=model.getPages()[0].resources.entries;
    const xObjects=model.resolve(resources.XObject).entries;
    const stored=[];
    for (const swatch of record.swatches) {
        const stream=model.resolve(xObjects[swatch.id]);
        const {Filter:filter,DecodeParms:params,ColorSpace:space}=stream.dict.entries;
        assert.equal(space.value,'DeviceRGB');
        if (swatch.chained) {
            assert.deepEqual(filter.map(item=>item.value),['FlateDecode','DCTDecode']);
            assert.equal(params[0],null);
            assert.equal(model.resolve(params[1]).entries.ColorTransform,swatch.parameter);
        } else {
            assert.equal(filter.value,'DCTDecode');
            assert.equal(model.resolve(params)?.entries.ColorTransform,swatch.parameter);
        }
        const hash=sha(stream.data);
        assert.equal(hash,swatch.streamSha256);
        stored.push({id:swatch.id,stream:hash});
    }
    return stored;
}

async function echo(file,bytes,record) {
    const document=createPdfPreviewDocumentSource(file,bytes,{environmentBonds});
    const snapshot=await document.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageLimit:1});
    const seen=new Set();
    const page=await replacePdfImageUrls(snapshot.pages[0],async id=>{
        const original=await document.readOriginalImageResourceBuffer(id);
        const resource=await document.readImageResourceBuffer(id);
        const swatch=record.swatches.find(item=>item.id===resource.source.name);
        assert.ok(swatch,resource.source.name);
        assert.equal(original.mimeType,'image/jpeg');
        assert.equal(sha(original.buffer),swatch.jpegSha256);
        assert.equal(original.storedBytes,swatch.storedBytes);
        const adobe=Buffer.from('Adobe','ascii');
        assert.equal(original.buffer.indexOf(adobe),swatch.adobe===undefined?-1:6);
        if (swatch.adobe!==undefined) assert.equal(original.buffer[17],swatch.adobe);
        assert.equal(resource.mimeType,'image/png');
        seen.add(swatch.id);
        return 'data:'+resource.mimeType+';base64,'+resource.buffer.toString('base64');
    });
    assert.deepEqual([...seen].sort(),record.swatches.map(item=>item.id).sort());
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,browserRuntime});
    return {page,canvas,bytes:canvas.toBuffer('image/png')};
}

async function reference(file) {
    const bytes=execFileSync(poppler,['-r','72','-singlefile','-png',file]);
    const image=await loadImage(bytes),canvas=createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return {canvas,bytes};
}

const byte=value=>Math.max(0,Math.min(255,Math.round(value)));
function yCbCr([y,cb,cr]) {
    return [y+1.402*(cr-128),y-.344136*(cb-128)-.714136*(cr-128),y+1.772*(cb-128)].map(byte);
}
function assertRgb(actual,expected,description) {
    assert.ok(actual.every((value,index)=>Math.abs(value-expected[index])<=3),
        JSON.stringify({description,actual,expected}));
}
function checkPixels(canvas,record,updated,expectedRenderer) {
    const context=canvas.getContext('2d');
    const pixel=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data].slice(0,3);
    const probes=[[24,64],[64,64],[24,24],[64,24]];
    const {version,background,swatches,samples}=record;
    return swatches.map(swatch=>{
        const changed=updated&&swatch.id==='Raw';
        const shift=changed&&version==='1.0'?8:0;
        const opacity=changed&&version==='2.0'?.5:1;
        const values=probes.map(([x,y],index)=>{
            const rgb=swatch.expected?yCbCr(samples[index]):samples[index];
            const expected=rgb.map((value,channel)=>byte(opacity*value+(1-opacity)*background[channel]));
            const actual=pixel(swatch.x+x+shift,swatch.y+y);
            assertRgb(actual,expected,[version,expectedRenderer,swatch.id,index,updated]);
            return actual;
        });
        if (version==='1.0'&&swatch.id==='Raw') {
            assertRgb(pixel(swatch.x+6,swatch.y+65),changed?background:samples[0],
                [version,expectedRenderer,'Left edge',updated]);
        }
        return {id:swatch.id,values};
    });
}

async function inspect(file,input,record,label,updated=false) {
    execFileSync(qpdf,['--check',file]);
    const model=parsePdfDocumentModel(input);
    const images=checkGraph(model,record);
    const native=await echo(file,input,record);
    const independent=await reference(file);
    const target=join(output,label+'-'+record.filename.replace(/\.pdf$/u,''));
    writeFileSync(target+'-echo.png',native.bytes);
    writeFileSync(target+'-poppler.png',independent.bytes);
    const nativePixels=checkPixels(native.canvas,record,updated,'mokrew');
    const independentPixels=checkPixels(independent.canvas,record,updated,'Poppler');
    for (const swatch of nativePixels) {
        const expected=independentPixels.find(item=>item.id===swatch.id);
        swatch.values.forEach((pixel,index)=>assertRgb(pixel,expected.values[index],['mokrew',swatch.id,index,'Poppler']));
    }
    const chosen=native.page.images.find(image=>image.name==='Raw');
    assert.ok(chosen?.editTarget);
    return {frame:{echo:sha(native.bytes),poppler:sha(independent.bytes)},images,nativePixels,independentPixels,chosen};
}

const results=[];
for (const record of manifest) {
    const source=join(fixtures,record.filename);
    const input=readFileSync(source);
    assert.equal(sha(input),record.sha256);
    const {chosen,...sourceRender}=await inspect(source,input,record,'original');
    const session=createPdf2DocumentSession(source,input,{environmentBonds});
    const first=record.swatches[0];
    const edit=record.version==='1.0'
        ? {kind:'pdf.setImagePlacement',x:first.x+12,y:first.y+4,width:80,height:80}
        : {kind:'pdf.setImageOpacity',opacity:.5};
    const editCommand={...edit,pageNumber:1,imageName:chosen.name,target:chosen.editTarget};
    assert.equal(session.apply(editCommand).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const saved=Buffer.from(session.save());
    session.close();
    const reopened=join(output,'reopened-'+record.filename);
    writeFileSync(reopened,saved);
    const {chosen:updatedChosen,...reopenedRender}=await inspect(reopened,readFileSync(reopened),record,'native-saved',true);
    assert.ok(updatedChosen.editTarget);
    assert.deepEqual(reopenedRender.images,sourceRender.images);
    for (const renderer of Object.keys(sourceRender.frame)) assert.notEqual(reopenedRender.frame[renderer],sourceRender.frame[renderer]);
    assert.deepEqual(readFileSync(source),input);
    results.push({status:'verified',source,sourceSha256:sha(input),reopened,reopenedSha256:sha(saved),
        version:record.version,pages:1,command:edit.kind,sourceRender,reopenedRender,renderers:['echo','poppler']});
}
const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1'?readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,verified:results.length,unverified:0},results},null,2)+'\n');
console.log(`Verified JPEG color conversion, Adobe marker precedence, and lossless native PDF editing in ${results.length} PDFs.`);
