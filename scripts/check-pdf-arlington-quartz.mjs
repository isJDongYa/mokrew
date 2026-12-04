import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const directory=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-graphics');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-quartz-shadow');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(file,base=native)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',join(tree,'node_modules/@mokrew/document/dist/canvas'));
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
const manifest=JSON.parse(readFileSync(join(directory,'manifest.json'),'utf8')).find(row=>row.filename==='pdf12-quartz-drop-shadow.pdf');
const original=join(directory,manifest.filename);
const bytes=readFileSync(original);
assert.equal(hash(bytes),manifest.sha256);
mkdirSync(output,{recursive:true});

const swift=join(output,'draw-with-quartz.swift');
const quartz=join(output,'draw-with-quartz');
writeFileSync(swift,`import CoreGraphics
import Foundation
import ImageIO
import UniformTypeIdentifiers
let input=URL(fileURLWithPath: CommandLine.arguments[1])
let output=URL(fileURLWithPath: CommandLine.arguments[2])
let pdf=CGPDFDocument(input as CFURL)!
let page=pdf.page(at: 1)!
let bounds=page.getBoxRect(.mediaBox)
let context=CGContext(data:nil,width:Int(bounds.width),height:Int(bounds.height),
  bitsPerComponent:8,bytesPerRow:0,space:CGColorSpaceCreateDeviceRGB(),
  bitmapInfo:CGImageAlphaInfo.premultipliedLast.rawValue)!
context.drawPDFPage(page)
let writer=CGImageDestinationCreateWithURL(output as CFURL,UTType.png.identifier as CFString,1,nil)!
CGImageDestinationAddImage(writer,context.makeImage()!,nil)
precondition(CGImageDestinationFinalize(writer))
`);
execFileSync('swiftc',[swift,'-o',quartz]);

async function verify(path,input,label) {
    const doc=parsePdfDocumentModel(input);
    assert.equal(doc.header.version,'1.2');
    const graphics=doc.resolve(doc.getPages()[0].resources.entries.ExtGState).entries;
    const get=ref=>doc.resolve(doc.resolve(ref).entries['AAPL:ST']);
    const shadow=get(graphics.Applied).entries;
    assert.equal(shadow.Type.value,'Style');
    assert.equal(shadow.Subtype.value,'Shadow');
    assert.deepEqual(shadow.Offset,[12,-14]);
    assert.equal(shadow.Radius,10);
    assert.equal(shadow.ColorSpace.value,'DeviceRGB');
    assert.deepEqual(shadow.Color,[.04,.1,.33,.8]);
    assert.equal(get(graphics.Cleared).value,'None');
    execFileSync(qpdf,['--check',path]);
    const source=createPdfPreviewDocumentSource(path,input,{environmentBonds});
    const preview=await source.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
    const surface=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas:surface,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
    const echo=surface.toBuffer('image/png');
    const quartzPath=join(output,label+'-quartz.png');
    execFileSync(quartz,[path,quartzPath]);
    const witnesses={echo,quartz:readFileSync(quartzPath)};
    const probes={};
    writeFileSync(join(output,label+'-echo.png'),echo);
    for (const [reader,png] of Object.entries(witnesses)) {
        const raster=await loadImage(png);
        const canvas=createCanvas(raster.width,raster.height), context=canvas.getContext('2d');
        context.drawImage(raster,0,0);
        const pixel=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data].slice(0,3);
        const values=Object.fromEntries(Object.entries({shadow:[60,84],edge:[60,69],cleared:[175,84],
            restoredShadow:[288,84],outerRestored:[60,22],base:[58,111]}).map(([name,[x,y]])=>[name,pixel(x,y)]));
        for (const sample of [values.shadow,values.restoredShadow]) {
            assert.ok(sample[0]<150 && sample[2]>sample[0]+24,JSON.stringify({reader,values}));
        }
        assert.ok(values.edge[0]>values.shadow[0]+30,JSON.stringify({reader,values}));
        assert.ok(values.cleared.every(value=>value>245) && values.outerRestored.every(value=>value>245),JSON.stringify({reader,values}));
        assert.ok(values.base[1]>values.base[0]+65,JSON.stringify({reader,values}));
        assert.ok(values.shadow.every((value,index)=>Math.abs(value-values.restoredShadow[index])<=5),JSON.stringify({reader,values}));
        probes[reader]=values;
    }
    return {hashes:Object.fromEntries(Object.entries(witnesses).map(([reader,png])=>[reader,hash(png)])),probes};
}

const initial=await verify(original,bytes,'original');
const session=createPdf2DocumentSession(original,bytes,{environmentBonds});
assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:'Reviewed Quartz shadow samples'}}).changed,true);
assert.equal(session.undo(),true);
assert.equal(session.redo(),true);
const edited=Buffer.from(session.save());
session.close();
const reopened=join(output,'native-shadow-reopened.pdf');
writeFileSync(reopened,edited);
assert.deepEqual(await verify(reopened,edited,'reopened'),initial);
writeFileSync(join(output,'results.json'),JSON.stringify({sha256:hash(bytes),reopenedSha256:hash(edited),...initial},null,2)+'\n');
const lock=join(tree,'tree-lock.sha256');
const treeLock=existsSync(lock) ? readFileSync(lock,'utf8').trim() : undefined;
const results=[{source:original,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(edited),
    version:'1.2',status:'verified',pages:1,renderers:Object.keys(initial.hashes)}];
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results},null,2)+'\n');
console.log('Verified actual Quartz and Echo shadows, nested graphics-state restoration, and native AST save/reopen.');
