import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-legacy-transfer');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-legacy-transfer');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
assert.ok(process.env.MOKREW_REFERENCE_PDFJS,'Set MOKREW_REFERENCE_PDFJS to the unpacked PDF.js 6.5.438 package');
const reference=resolve(process.env.MOKREW_REFERENCE_PDFJS);
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const shared=join(tree,'node_modules/@mokrew/document/dist/canvas');
const load=(file,base=runtime)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {applyPdfPreviewRgbTransfer}=await load('display/pdfPreviewRgbTransfer.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',shared);
const require=createRequire(join(runtime,'pdfEngine.js'));
const {createCanvas,DOMMatrix,Image,ImageData,Path2D}=require('@napi-rs/canvas');
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const PDFJS=await load('legacy/build/pdf.mjs',reference);
assert.equal(PDFJS.version,'6.5.438');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const sha=data=>createHash('sha256').update(data).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
mkdirSync(output,{recursive:true});

function nativeGraph(model,record) {
    assert.equal(model.header.version,record.version);
    assert.equal(model.getPages().length,1);
    const resources=model.getPages()[0].resources.entries;
    const graphics=model.resolve(resources.ExtGState).entries;
    const entries=key=>model.resolve(graphics[key]).entries;
    const source=entries('Invert').TR,invert=model.resolve(source);
    assert.equal(source.kind,'ref');
    assert.equal(invert.dict.entries.FunctionType,0);
    assert.equal(sha(invert.data),record.transferTableSha256);
    assert.equal(entries('Reset').TR.value,'Identity');
    if (record.version==='1.3') {
        assert.deepEqual(entries('Priority').TR,source);
        assert.equal(model.resolve(entries('Priority').TR2).entries.N,2);
        assert.equal(entries('Platform').TR2.value,'Default');
        const array=entries('Channels').TR2;
        assert.equal(array.kind,'ref');
        const maps=model.resolve(array);
        assert.equal(maps.length,4);
        assert.equal(maps[1].value,'Identity');
        assert.deepEqual(maps[2],source);
        assert.equal(entries('Power').TR.kind,'dict');
        assert.equal(entries('Power').TR.entries.FunctionType,2);
        assert.equal(entries('Calculator').TR.kind,'ref');
        assert.equal(model.resolve(entries('Calculator').TR).dict.entries.FunctionType,4);
        assert.equal(model.resolve(entries('Calculator').TR).data.toString('ascii'),'{ dup mul }');
    }
}

async function native(file,bytes,usage='View') {
    const document=createPdfPreviewDocumentSource(file,bytes,{environmentBonds,layers:{usage}});
    const preview=await document.createPreviewSnapshot(()=>undefined,{pageLimit:1});
    const comparison=document.comparisonSnapshot(1,()=>undefined);
    const page=preview.pages[0],canvas=createCanvas(1,1);
    assert.deepEqual(page.renderOps,comparison.preview.pages[0].renderOps);
    await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale:1,browserRuntime});
    return {canvas,bytes:canvas.toBuffer('image/png'),ops:page.renderOps,runs:comparison.runs};
}

async function pdfjs(bytes) {
    const opening=PDFJS.getDocument({data:new Uint8Array(bytes),isEvalSupported:false,
        standardFontDataUrl:join(reference,'standard_fonts')+'/',useSystemFonts:false});
    try {
        const document=await opening.promise;
        const page=await document.getPage(1),viewport=page.getViewport({scale:1});
        const canvas=createCanvas(viewport.width,viewport.height);
        await page.render({canvas,canvasContext:canvas.getContext('2d'),viewport}).promise;
        return {canvas,bytes:canvas.toBuffer('image/png')};
    } finally {
        await opening.destroy();
    }
}

function pixel(canvas,x,y) {
    return [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
}

function transform(color,kind) {
    if (kind==='invert') return color.map(value=>1-value);
    if (kind==='square') return color.map(value=>value*value);
    if (kind==='channels') return [color[0]**2,color[1],1-color[2]];
    return color;
}

function near(actual,expected,description,tolerance=2) {
    assert.ok(actual.every((value,index)=>Math.abs(value-expected[index])<=tolerance),
        JSON.stringify({description,actual,expected}));
}

function checkPaint(canvas,record,printed=false) {
    const rgb=color=>color.map(value=>Math.round(value*255));
    return record.panels.map(({x,y,label,transfer})=>{
        const effective=printed?'none':transfer;
        const fill=pixel(canvas,x+98,y+22);
        const stroke=pixel(canvas,x+98,y+39);
        near(fill,rgb(transform(record.fill,effective)),label+' fill');
        near(stroke,rgb(transform(record.stroke,effective)),label+' stroke');
        return {label,fill,stroke};
    });
}

function checkGlyphs(canvas,record) {
    const panel=record.panels[1];
    const context=canvas.getContext('2d');
    const background=pixel(canvas,panel.x+102,panel.y+23);
    const pixels=context.getImageData(panel.x+12,canvas.height-(panel.y+30),80,18).data;
    let ink=0;
    for (let index=0;index<pixels.length;index+=4) {
        if (pixels[index]<background[0]-35 && pixels[index+1]>background[1]+20 && pixels[index+2]>background[2]+4) ink++;
    }
    assert.ok(ink>25,`Only ${ink} glyph pixels use the mapped text color`);
    return ink;
}

async function inspect(path,bytes,record,label,updated=false) {
    execFileSync(qpdf,['--check',path]);
    nativeGraph(parsePdfDocumentModel(bytes),record);
    const echo=await native(path,bytes);
    const independent=await pdfjs(bytes);
    const program=echo.ops.filter(operation=>operation.type==='setTransferFunction').map(operation=>operation.transferFunction.kind);
    assert.deepEqual(program,record.version==='1.2'?['lookup','lookup','identity']:
        ['lookup','lookup','identity','lookup','default','component','lookup','lookup']);
    const obstructed=[...echo.ops,{type:'setGraphicsAlpha',fillAlpha:.5,strokeAlpha:1}];
    assert.equal(applyPdfPreviewRgbTransfer(obstructed),obstructed);
    const image={echo:sha(echo.bytes),pdfjs:sha(independent.bytes)};
    const prefix=join(output,label+'-'+record.filename.slice(0,-4));
    writeFileSync(prefix+'-echo.png',echo.bytes);
    writeFileSync(prefix+'-pdfjs.png',independent.bytes);
    const echoPaint=checkPaint(echo.canvas,record);
    const pdfjsPaint=checkPaint(independent.canvas,record);
    for (const [index,panel] of echoPaint.entries()) {
        near(panel.fill,pdfjsPaint[index].fill,panel.label+' reference fill');
        near(panel.stroke,pdfjsPaint[index].stroke,panel.label+' reference stroke');
    }
    const firstGlyph=echo.runs.find(run=>run.text===(updated?'Measured':'Calibrate'));
    assert.ok(firstGlyph?.editTarget);
    const textInk={echo:checkGlyphs(echo.canvas,record),pdfjs:checkGlyphs(independent.canvas,record)};
    return {image,program,echoPaint,pdfjsPaint,textInk,target:firstGlyph.editTarget};
}

const results=[];
for (const record of manifest) {
    const source=join(fixtures,record.filename),input=readFileSync(source);
    assert.equal(sha(input),record.sha256);
    const {target,...sourceRender}=await inspect(source,input,record,'original');
    const printed=await native(source,input,'Print');
    assert.notEqual(sha(printed.bytes),sourceRender.image.echo);
    const printPaint=checkPaint(printed.canvas,record,true);
    const session=createPdf2DocumentSession(source,input,{environmentBonds});
    const command={kind:'pdf.replaceText',pageNumber:1,target,text:'Measured'};
    assert.equal(session.apply(command).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const saved=Buffer.from(session.save());
    session.close();
    const reopened=join(output,'reopened-'+record.filename);
    writeFileSync(reopened,saved);
    const {target:replacement,...reopenedRender}=await inspect(reopened,readFileSync(reopened),record,'native-saved',true);
    assert.ok(replacement);
    assert.deepEqual(sourceRender.echoPaint,reopenedRender.echoPaint);
    assert.deepEqual(sourceRender.pdfjsPaint,reopenedRender.pdfjsPaint);
    for (const renderer of Object.keys(sourceRender.image)) assert.notEqual(sourceRender.image[renderer],reopenedRender.image[renderer]);
    assert.deepEqual(readFileSync(source),input);
    results.push({status:'verified',source,sourceSha256:sha(input),reopened,reopenedSha256:sha(saved),version:record.version,pages:1,
        command:command.kind,sourceRender,reopenedRender,printPaint,renderers:['echo','pdfjs']});
}
const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1'?readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,
    verified:results.length,unverified:0},results},null,2)+'\n');
console.log('Verified visible legacy transfer curves in RGB fills, strokes and glyphs; print remains separate.');
