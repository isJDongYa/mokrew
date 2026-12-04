import assert from 'node:assert/strict';
import {execFileSync,spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-fax-rows');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-fax-rows');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const shared=join(tree,'node_modules/@mokrew/document/dist/canvas');
const load=(file,base=runtime)=>import(pathToFileURL(join(base,file)).href);
const {decodePdfStreamData}=await load('filters/pdfFilters.js');
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await load('document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',shared);
const {replacePdfImageUrls}=await load('images.js',shared);
const require=createRequire(join(runtime,'pdfEngine.js'));
const {createCanvas,DOMMatrix,Image,ImageData,Path2D,loadImage}=require('@napi-rs/canvas');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
const sha=data=>createHash('sha256').update(data).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
mkdirSync(output,{recursive:true});

function decodeTiff(encoded,compression) {
    return execFileSync(python,['-c',`
import io, struct, sys
from PIL import Image, features
assert features.check_codec('libtiff')
width, height, compression = map(int,sys.argv[1:])
data = sys.stdin.buffer.read()
entries = {256:(4,width),257:(4,height),258:(3,1),259:(3,compression),262:(3,0),
           266:(3,1),273:(4,0),277:(3,1),278:(4,height),279:(4,len(data)),284:(3,1)}
if compression == 3:
    entries[292]=(4,0)
entries[273] = (4, 8+2+12*len(entries)+4)
header = b'II*\\0' + struct.pack('<IH',8,len(entries))
body = b''.join(struct.pack('<HHII',tag,kind,1,value) for tag,(kind,value) in sorted(entries.items()))
with Image.open(io.BytesIO(header+body+bytes(4)+data)) as image:
    image.load()
    assert image.size == (width,height)
    sys.stdout.buffer.write(image.tobytes())
`,String(manifest.width),String(manifest.height),String(compression)],{input:encoded});
}

function graph(model,updated) {
    assert.equal(model.header.version,manifest.version);
    assert.equal(model.getPages().length,1);
    const resources=model.getPages()[0].resources.entries;
    const images=model.resolve(resources.XObject).entries;
    const verified=manifest.swatches.map(swatch=>{
        const image=model.resolve(images[swatch.name]);
        const entries=image.dict.entries;
        assert.equal(entries.Filter.value,'CCITTFaxDecode');
        assert.deepEqual(entries.DecodeParms.entries,swatch.parms);
        assert.equal(sha(image.data),swatch.streamSha256);
        assert.equal(sha(decodePdfStreamData(image.data,image.dict)),swatch.expectedSha256);
        const reference=swatch.repairedStream?Buffer.from(swatch.repairedStream,'hex'):image.data;
        assert.equal(sha(decodeTiff(reference,swatch.tiffCompression)),swatch.expectedSha256);
        return {id:swatch.name,stream:swatch.streamSha256,raw:swatch.expectedSha256};
    });
    if (updated) assert.equal(model.resolve(resources.ExtGState).entries.EchoInkImageAlpha500000.entries.ca,.5);
    return {verified,images};
}

async function echo(path,bytes) {
    const document=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
    const preview=await document.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageLimit:1});
    const page=await replacePdfImageUrls(preview.pages[0],async id=>{
        const resource=await document.readImageResourceBuffer(id);
        assert.equal(resource.mimeType,'image/png');
        return 'data:'+resource.mimeType+';base64,'+resource.buffer.toString('base64');
    });
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale:1,browserRuntime});
    const target=page.images.find(item=>item.name==='Aligned')?.editTarget;
    assert.ok(target);
    return {canvas,bytes:canvas.toBuffer('image/png'),target};
}

async function renderReference(path) {
    const result=spawnSync(poppler,['-r','72','-singlefile','-png',path],{maxBuffer:16*1024*1024});
    assert.equal(result.status,0,result.stderr?.toString());
    const image=await loadImage(result.stdout);
    const canvas=createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return {canvas,bytes:result.stdout,diagnostics:result.stderr.toString().trim()};
}

function raster(canvas,updated,sourceDamaged=false) {
    const context=canvas.getContext('2d');
    return manifest.swatches.map(swatch=>{
        const opacity = updated && swatch.name === 'Aligned' ? 0.5 : 1;
        const packed=Buffer.from(swatch.rows,'hex');
        const paints=[];
        for (let y=0;y<manifest.height;y+=1) {
            for (let x=0;x<manifest.width/8;x+=1) {
                const px=swatch.x+(x+.5)*swatch.widthInPage/(manifest.width/8);
                const py=canvas.height-swatch.y-swatch.heightInPage+(y+.5)*swatch.heightInPage/manifest.height;
                const sample=packed[y*(manifest.width/8)+x];
                const rgb=[...context.getImageData(px,py,1,1).data].slice(0,3);
                const expected=manifest.background.map(value=>Math.round(value*(1-opacity)+sample*opacity));
                if (!(sourceDamaged&&swatch.repairedStream)) {
                    assert.ok(rgb.every((value,index)=>Math.abs(value-expected[index])<=2),JSON.stringify({swatch:swatch.name,x,y,rgb,expected}));
                }
                paints.push(rgb);
            }
        }
        return {id:swatch.name,paints};
    });
}

function verifyOperativeRules(model,images) {
    const framed=model.resolve(images.Framed),aligned=model.resolve(images.Aligned),damaged=model.resolve(images.Recovered);
    const withParams=(stream,changed,height)=>({kind:'dict',entries:{...stream.dict.entries,Height:height,
        DecodeParms:{kind:'dict',entries:{...stream.dict.entries.DecodeParms.entries,...changed}}}});
    assert.equal(decodePdfStreamData(framed.data,withParams(framed,{EndOfBlock:false})).length,8);
    assert.equal(decodePdfStreamData(framed.data,withParams(framed,{EndOfLine:false})).length,32);
    assert.throws(()=>decodePdfStreamData(aligned.data,withParams(aligned,{EndOfLine:true},manifest.height)),/end-of-line marker/u);
    assert.throws(()=>decodePdfStreamData(aligned.data,withParams(aligned,{EndOfBlock:true},manifest.height)),
        /CCITT Fax/u);
    assert.throws(()=>decodePdfStreamData(damaged.data,withParams(damaged,{DamagedRowsBeforeError:1},manifest.height)),
        /CCITT Fax/u);
    const wronglyAligned=()=>decodePdfStreamData(aligned.data,withParams(aligned,{EncodedByteAlign:false},manifest.height));
    let result;
    try { result=wronglyAligned(); } catch (error) { assert.match(error.message,/CCITT Fax/u); }
    if (result) assert.notEqual(sha(result),manifest.swatches.find(item=>item.name==='Aligned').expectedSha256);
}

async function inspect(path,bytes,phase,updated=false) {
    execFileSync(qpdf,['--check',path]);
    const model=parsePdfDocumentModel(bytes);
    const {verified,images}=graph(model,updated);
    verifyOperativeRules(model,images);
    const native=await echo(path,bytes);
    const reference=await renderReference(path);
    const recovery=manifest.swatches.find(item=>item.name==='Recovered');
    const image=model.resolve(images.Recovered);
    const referencePdf=join(output,phase+'-recovery-reference.pdf');
    writeFileSync(referencePdf,createPdfIncrementalUpdate(model,{objects:[
        {ref:images.Recovered,value:{...image,data:Buffer.from(recovery.repairedStream,'hex')}},
    ]}));
    const repaired=await renderReference(referencePdf);
    const actual=raster(native.canvas,updated);
    const directPoppler=raster(reference.canvas,updated,true);
    const equivalentPoppler=raster(repaired.canvas,updated);
    writeFileSync(join(output,phase+'-echo.png'),native.bytes);
    writeFileSync(join(output,phase+'-poppler.png'),reference.bytes);
    writeFileSync(join(output,phase+'-recovery-reference-poppler.png'),repaired.bytes);
    const status=directPoppler[2].paints.every((pixel,index)=>pixel.every((sample,channel)=>
        Math.abs(sample-actual[2].paints[index][channel])<=2));
    return {target:native.target,streamRecords:verified,images:{echo:sha(native.bytes),poppler:sha(reference.bytes),
        popplerRepairedControl:sha(repaired.bytes)},actual,directPoppler,equivalentPoppler,directPopplerRecoveryMatched:status,
        diagnostics:reference.diagnostics};
}

const source=join(fixtures,manifest.filename),input=readFileSync(source);
assert.equal(sha(input),manifest.sha256);
const {target,...sourceRender}=await inspect(source,input,'original');
const session=createPdf2DocumentSession(source,input,{environmentBonds});
const command={kind:'pdf.setImageOpacity',pageNumber:1,imageName:'Aligned',target,opacity:.5};
assert.equal(session.apply(command).changed,true);
assert.equal(session.undo(),true);
assert.equal(session.redo(),true);
const saved=Buffer.from(session.save());
session.close();
const reopened=join(output,'reopened-'+manifest.filename);
writeFileSync(reopened,saved);
const {target:nextTarget,...reopenedRender}=await inspect(reopened,readFileSync(reopened),'native-saved',true);
assert.ok(nextTarget);
assert.deepEqual(reopenedRender.streamRecords,sourceRender.streamRecords);
for (const renderer of Object.keys(sourceRender.images)) assert.notEqual(reopenedRender.images[renderer],sourceRender.images[renderer]);
assert.deepEqual(readFileSync(source),input);
const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1'?readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
const result={status:'verified',source,sourceSha256:sha(input),reopened,reopenedSha256:sha(saved),version:manifest.version,pages:1,
    command:command.kind,sourceRender,reopenedRender,renderers:['echo','poppler','libtiff'],
    recoveryReference:'PDF and TIFF encode the explicitly reconstructed rows; original damage is rendered by mokrew.'};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results:[result]},null,2)+'\n');
console.log('Verified framed and aligned fax rows, damage recovery, and native save/reopen.');
