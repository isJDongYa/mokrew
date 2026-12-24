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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { canvas as surfaceKit, environmentBonds } from './support/raster.mjs';
import { pdfjsReference } from './support/pdfjs-reference.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sha as digest } from './support/runtime.mjs';
import { original as registered, archive } from './support/arlington-fixtures.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const group = 'arlington-jpx-graphics-state';
const manifest = JSON.parse(registered(group,'manifest.json'));
const fixtures = archive(group, ...manifest.map(row => row.filename));
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {createPdfIncrementalUpdate}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
const {createPdfPreviewDocumentSource}=await engine('pdfEngine');
const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
const {replacePdfImageUrls}=await installed('document/dist/canvas/images.js');
const qpdf=process.env.MOKREW_TEST_QPDF??packageFile('sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_TEST_PDFTOPPM??'pdftoppm';
const sha = digest;
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
mkdirSync(output,{recursive:true});

async function echo(file,bytes) {
    const document=createPdfPreviewDocumentSource(file,bytes,{environmentBonds});
    const preview=await document.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageLimit:1});
    const page=await replacePdfImageUrls(preview.pages[0],async id=>{
        const result=await document.readImageResourceBuffer(id);
        return 'data:'+result.mimeType+';base64,'+result.buffer.toString('base64');
    });
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale:1,browserRuntime});
    return {page,canvas,bytes:canvas.toBuffer('image/png'),runs:document.comparisonSnapshot(1,(_,id)=>id).runs};
}

async function referenceGraphics(file) {
    const bytes=execFileSync(poppler,['-r','72','-singlefile','-png',file]);
    const image=await loadImage(bytes),canvas=createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return {canvas,bytes};
}

const pixel=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
function assertRgb(actual,expected,tolerance) {
    assert.ok(actual.every((value,index)=>Math.abs(value-expected[index])<=tolerance),JSON.stringify({actual,expected,tolerance}));
}

function jpxGraph(model,record) {
    const page=model.getPages()[0];
    const objects=model.resolve(page.resources.entries.XObject).entries;
    return [0,1,2].map(mode=>{
        const value=model.resolve(objects['Alpha'+mode]);
        assert.equal(value.dict.entries.Filter.value,'JPXDecode');
        assert.equal(value.dict.entries.SMaskInData,mode);
        assert.equal(value.dict.entries.SMask,undefined);
        assert.equal(sha(value.data),mode===2?record.premultipliedSha256:record.straightSha256);
        return sha(value.data);
    });
}

function jpxPixels(canvas,layerOpacity=1) {
    const background=[51,85,119];
    const colors=[[224,64,32],[45,185,226]];
    const rows=[];
    for (const [row,y] of [108,54].entries()) for (const mode of [0,1,2]) for (const [column,encodedOpacity] of [0,1/3,2/3,1].entries()) {
        const opacity=(mode===0?1:encodedOpacity)*(mode===2?layerOpacity:1);
        const expected=colors[row].map((value,index)=>Math.round(value*opacity+background[index]*(1-opacity)));
        const actual=pixel(canvas,20+142*mode+15+30*column,y);
        assertRgb(actual,expected,3);
        rows.push({source:mode,x:column,y:row,actual});
    }
    return rows;
}

function graphicsGraph(model,record) {
    const states=model.resolve(model.getPages()[0].resources.entries.ExtGState).entries;
    const ribbon=model.resolve(states.Ribbon).entries,footnote=model.resolve(states.Footnote).entries;
    const [font,size]=model.resolve(ribbon.Font);
    assert.equal(font.kind,'ref');
    assert.equal(model.resolve(font).entries.BaseFont.value,'Courier');
    assert.equal(size,19);
    assert.equal(model.resolve(footnote.Font)[1],9);
    assert.deepEqual(ribbon.D,[record.expectedDash,record.phase]);
    assert.equal(ribbon.FL,record.flatness);
}

function graphicsPixels(canvas) {
    const dash=[29,38,46,57,67].map(x=>pixel(canvas,x,95));
    assert.ok(dash.filter((_,i)=>i%2===0).every(rgb=>rgb[0]<75),JSON.stringify(dash));
    assert.ok(dash.filter((_,i)=>i%2===1).every(rgb=>rgb[0]>245),JSON.stringify(dash));
    const text=canvas.getContext('2d').getImageData(24,20,236,20).data;
    let textInk=0;
    for (let i=0;i<text.length;i+=4) if (text[i]<120) textInk++;
    assert.ok(textInk>100);
    return {dash,textInk};
}

async function verifyFlatnessControl(path,model,rendered) {
    const states=model.resolve(model.getPages()[0].resources.entries.ExtGState).entries;
    const ref=states.Ribbon;
    const entries=model.resolve(ref).entries;
    const refined=createPdfIncrementalUpdate(model,{objects:[{ref,value:{kind:'dict',entries:{...entries,FL:.03}}}]});
    const low=await echo(path,refined);
    const pixels=(canvas,x,y,width,height)=>canvas.getContext('2d').getImageData(x,y,width,height).data;
    assert.deepEqual(pixels(low.canvas,0,10,390,128),pixels(rendered.canvas,0,10,390,128));
    const curved=pixels(rendered.canvas,15,145,355,60);
    const refinedCurve=pixels(low.canvas,15,145,355,60);
    let changed=0;
    for (let offset=0;offset<curved.length;offset+=4) if (curved[offset]!==refinedCurve[offset]) changed++;
    assert.ok(changed>25,`Only ${changed} curve pixels changed with a distinct flatness`);
    writeFileSync(join(output,'flatness-native-control.png'),low.bytes);
    return changed;
}

async function inspect(path,bytes,record,label,updated=false) {
    execFileSync(qpdf,['--check',path]);
    const model=parsePdfDocumentModel(bytes);
    assert.equal(model.header.version,record.version);
    assert.equal(model.getPages().length,1);
    const native=await echo(path,bytes);
    const jpx=Boolean(record.straightSha256);
    const existing=join(output,label+'-'+record.filename.replace(/\.pdf$/u,''));
    writeFileSync(existing+'-echo.png',native.bytes);
    const render={echo:sha(native.bytes)};
    if (jpx) {
        jpxGraph(model,record);
        const selected=native.page.images.find(image=>image.name==='Alpha2');
        assert.ok(selected?.editTarget,JSON.stringify(selected));
        const opacity=updated ? .5 : 1;
        const echoProbes=jpxPixels(native.canvas,opacity);
        const pdfjs=await pdfjsReference(path,existing+'-pdfjs.png',native.canvas);
        return {command:{kind:'pdf.setImageOpacity',pageNumber:1,imageName:selected.name,target:selected.editTarget,opacity:.5},
            render,echoProbes,reference:{pdfjs}};
    }
    const independent=await referenceGraphics(path);
    writeFileSync(existing+'-poppler.png',independent.bytes);
    render.poppler=sha(independent.bytes);
    graphicsGraph(model,record);
    const text=updated?'Survey approved':'Survey boundary';
    assert.deepEqual(native.runs.map(run=>[run.text,run.fontName,run.fontSize]),[[text,'Courier',19],
        ['Fine scale','Courier',9],['Ribbon restored','Courier',19],['Separate direct text font','Courier',10]]);
    assert.ok(native.runs.every(run=>run.glyphOutlineStatus==='rendered'));
    const target=native.runs[0].editTarget;
    assert.ok(target);
    const dash=native.page.renderOps.find(command=>command.type==='setDash');
    assert.deepEqual(dash,{type:'setDash',dashArray:record.expectedDash,phase:record.phase});
    assert.ok(native.page.renderOps.some(command=>command.type==='setFlatnessTolerance' && command.flatness===record.flatness));
    const changedCurvePixels=await verifyFlatnessControl(path,model,native);
    return {command:{kind:'pdf.replaceText',pageNumber:1,target,text:'Survey approved'},render,changedCurvePixels,
        echoProbes:graphicsPixels(native.canvas),referenceProbes:graphicsPixels(independent.canvas)};
}

const results=[];
for (const record of manifest) {
    const source=join(fixtures,record.filename),input=readFileSync(source);
    assert.equal(sha(input),record.sha256);
    const before=await inspect(source,input,record,'original');
    const session=createPdf2DocumentSession(source,input,{environmentBonds});
    assert.equal(session.apply(before.command).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const edited=Buffer.from(session.save());
    session.close();
    const reopened=join(output,'reopened-'+record.filename);
    writeFileSync(reopened,edited);
    const after=await inspect(reopened,readFileSync(reopened),record,'native-saved',true);
    assert.notEqual(after.render.echo,before.render.echo);
    if (before.render.poppler) assert.notEqual(after.render.poppler,before.render.poppler);
    assert.deepEqual(readFileSync(source),input);
    const {command,...sourceRender}=before;
    const {command:unused,...reopenedRender}=after;
    results.push({status:'verified',source,sourceSha256:sha(input),reopened,reopenedSha256:sha(edited),pages:1,
        version:record.version,command:command.kind,sourceRender,reopenedRender,renderers:Object.keys(sourceRender.render)});
}
const treeLock=buildId();
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,verified:results.length,unverified:0},results},null,2)+'\n');
console.log(`Verified ${results.length} image and graphics-state PDFs with native edits and pixel checks.`);
