import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [fixturePath,outputPath]=process.argv.slice(2);
const fixtures=resolve(fixturePath);
const output=resolve(outputPath);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,path)=>import(pathToFileURL(join(base,path)).href);
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(runtime,'pdfEngine.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF ?? join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const translated=(path,dx,dy)=>path.map(segment=>segment.map((value,index)=>value+(index%2===0 ? dx : dy)));
const byObject=(model,number)=>model.objects.get(number+' 0').value.entries;
const annotationId=number=>'annot:'+number+':0';

async function raster(file,bytes,pageNumber,layers) {
    const reader=createPdfPreviewDocumentSource(file,bytes,options);
    const view=await reader.createPreviewSnapshot(id=>id,{pageOffset:pageNumber-1,pageLimit:1,layers});
    const native=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas:native,page:view.pages[0],scale:1,renderResources:view.renderResources,browserRuntime});
    const independentBytes=execFileSync('pdftoppm',['-r','72','-f',String(pageNumber),'-l',String(pageNumber),
        '-singlefile','-png',file],{timeout:10000,maxBuffer:16*1024*1024,stdio:['ignore','pipe','pipe']});
    const image=await loadImage(independentBytes);
    const independent=createCanvas(image.width,image.height);
    independent.getContext('2d').drawImage(image,0,0);
    return {echo:native,poppler:independent};
}

function inkPixels(canvas,rect,select) {
    const [x,y,right,top]=rect.map(Math.round);
    const samples=canvas.getContext('2d').getImageData(x,canvas.height-top,right-x,top-y).data;
    let total=0;
    for (let pixel=0;pixel<samples.length;pixel+=4) if (select(samples[pixel],samples[pixel+1],samples[pixel+2])) total++;
    return total;
}
const colored=(r,g,b)=>b>r+20 && g>r+12 || r>b+30 && r>g+30;
const red=(r,g,b)=>r>b+40 && r>g+50;

function inspect(snapshot,fixture) {
    assert.equal(snapshot.version,fixture.version);
    for (const item of fixture.annotations) {
        const displayed=snapshot.pages[item.page-1].annotations.find(annot=>annot.id===annotationId(item.object));
        assert.equal(displayed.subtype,item.subtype);
        assert.equal(displayed.contents,item.label);
        assert.equal(displayed.appearanceState,item.subtype==='Widget' ? 'Yes' : 'Selected');
        assert.equal(displayed.modifiedAt,'D:20261203081200Z');
        assert.equal(typeof displayed.structParent,'number');
        assert.equal(typeof displayed.optionalContentRef,'string');
        if (item.path) assert.deepEqual(displayed.path,item.path);
    }
}

function verifyRelationships(before,after,fixture) {
    for (const item of fixture.annotations) {
        const source=byObject(before,item.object);
        const revised=byObject(after,item.object);
        for (const field of ['AF','Contents','NM','Lang','OC','StructParent','Popup','IRT','RT','RC','CreationDate','Subj','AS']) {
            // Rebuilding a uniform appearance intentionally replaces a state map with a single appearance.
            if (fixture.version==='2.0' && item.path && field==='AS') continue;
            assert.deepEqual(revised[field],source[field],item.subtype+' '+field);
        }
    }
}

mkdirSync(output,{recursive:true});
const results=[];
for (const fixture of JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'))) {
    const file=join(fixtures,fixture.name);
    const original=readFileSync(file);
    assert.equal(hash(original),fixture.sha256);
    execFileSync(qpdf,['--check',file],{stdio:'pipe'});
    const model=parsePdfDocumentModel(original);
    const snapshot=await readPdfDocumentBuffer(file,original,options);
    inspect(snapshot,fixture);
    const sourcePages=[];
    for (const page of snapshot.pages) {
        const rasters=await raster(file,original,page.pageNumber);
        for (const [renderer,canvas] of Object.entries(rasters)) {
            writeFileSync(join(output,fixture.version+'-'+page.pageNumber+'-'+renderer+'.png'),canvas.toBuffer('image/png'));
        }
        sourcePages.push(rasters);
    }
    const ink=fixture.annotations.find(item=>item.subtype==='Ink');
    const polygon=fixture.annotations.find(item=>item.subtype==='Polygon');
    const polyline=fixture.annotations.find(item=>item.subtype==='PolyLine');
    for (const canvas of Object.values(sourcePages[0])) {
        for (const mark of [ink,polygon,polyline]) assert.ok(inkPixels(canvas,mark.rect,colored)>130,mark.subtype);
    }
    const session=createPdf2DocumentSession(file,original,options);
    const dx=174, dy=0;
    const moved=[ink.rect[0]+dx,ink.rect[1]+dy,ink.rect[2]+dx,ink.rect[3]+dy];
    let saved;
    try {
        assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:annotationId(ink.object),x:moved[0],y:moved[1]}).changed,true);
        if (fixture.version==='2.0') {
            const lipstick=[.82,.11,.15];
            assert.equal(session.apply({kind:'pdf.updateInkAnnotation',pageNumber:1,annotationId:annotationId(ink.object),color:lipstick,width:4}).changed,true);
            for (const shape of [polygon,polyline]) {
                assert.equal(session.apply({kind:'pdf.updateShapeAnnotation',pageNumber:1,
                    annotationId:annotationId(shape.object),color:lipstick,width:4}).changed,true);
            }
            assert.equal(session.undo(),true);
            assert.equal(session.redo(),true);
        }
        saved=Buffer.from(session.save());
    } finally { session.close(); }
    const destination=join(output,fixture.name.replace('.pdf','-reopened.pdf'));
    writeFileSync(destination,saved);
    execFileSync(qpdf,['--check',destination],{stdio:'pipe'});
    assert.deepEqual(saved.subarray(0,original.length),original);
    const reopened=parsePdfDocumentModel(saved);
    const updated=await readPdfDocumentBuffer(destination,saved,options);
    assert.equal(updated.version,fixture.version);
    assert.deepEqual(reopened.catalog.entries.OCProperties,model.catalog.entries.OCProperties);
    assert.deepEqual(reopened.catalog.entries.StructTreeRoot,model.catalog.entries.StructTreeRoot);
    verifyRelationships(model,reopened,fixture);
    const editedInk=updated.pages[0].annotations.find(item=>item.id===annotationId(ink.object));
    if (fixture.version==='2.0') {
        assert.deepEqual(editedInk.path,translated(ink.path,dx,dy));
        assert.deepEqual(editedInk.color,[.82,.11,.15]);
        for (const {object,path} of [polygon,polyline]) {
            const result=updated.pages[0].annotations.find(item=>item.id===annotationId(object));
            assert.deepEqual(result.path,path);
            assert.deepEqual(result.color,[.82,.11,.15]);
        }
    } else {
        assert.deepEqual(editedInk.rect,moved);
        assert.equal(editedInk.path,undefined);
        assert.deepEqual(editedInk.inkList,translated(snapshot.pages[0].annotations.find(item=>item.id===annotationId(ink.object)).inkList,dx,dy));
    }
    const editedRasters=await raster(destination,saved,1);
    for (const [renderer,canvas] of Object.entries(editedRasters)) {
        assert.ok(inkPixels(canvas,ink.rect,colored)<20,renderer+' clears the original ink region');
        assert.ok(inkPixels(canvas,moved,fixture.version==='2.0' ? red : colored)>140,renderer+' paints the moved ink');
        if (fixture.version==='2.0') for (const shape of [polygon,polyline]) {
            assert.ok(inkPixels(canvas,shape.rect,red)>140,renderer+' paints the changed '+shape.subtype);
        }
        writeFileSync(join(output,fixture.version+'-reopened-'+renderer+'.png'),canvas.toBuffer('image/png'));
    }
    for (const page of updated.pages.slice(1)) {
        const rasters=await raster(destination,saved,page.pageNumber);
        for (const [engine,canvas] of Object.entries(rasters)) {
            assert.deepEqual(canvas.toBuffer('image/png'),sourcePages[page.pageNumber-1][engine].toBuffer('image/png'));
        }
    }
    assert.deepEqual(readFileSync(file),original);
    results.push({file,version:fixture.version,pages:updated.pageCount,annotationCount:fixture.annotations.length,
        originalSha256:hash(original),reopened:destination,reopenedSha256:hash(saved)});
}
writeFileSync(join(output,'native-annotation-review.json'),JSON.stringify(results,null,2)+'\n');
console.log('Verified',results.reduce((pages,result)=>pages+result.pages,0),'pages and native annotation edits using both renderers.');
