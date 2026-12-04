import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {inflateSync} from 'node:zlib';
import * as canvas from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-dct-color-transform');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-dct-redaction');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=file=>import(pathToFileURL(join(runtime,file)).href);
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await load('document/pdfIncrementalUpdate.js');
const {createPdfContentRedactedCopy,pdfTextRedactionOptions}=await load('editing/pdfRedactedCopy.js');
const environment={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const record=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8')).find(item=>item.version==='2.0');
const source=join(fixtures,record.filename);
const input=readFileSync(source);
assert.equal(hash(input),record.sha256);
const affected=record.swatches.filter(swatch=>['Raw','FilterArray'].includes(swatch.id));
const session=createPdf2DocumentSession(source,input,{environmentBonds:environment});
for (const swatch of affected) {
    const command={kind:'pdf.addRedactAnnotation',pageNumber:1,x:swatch.x+10,y:swatch.y+53,width:25,height:24};
    assert.equal(session.apply(command).changed,true);
}
const marked=Buffer.from(session.save());
session.close();
mkdirSync(output,{recursive:true});
const markedPath=join(output,'native-marked.pdf');
writeFileSync(markedPath,marked);
execFileSync(qpdf,['--check',markedPath]);
const model=parsePdfDocumentModel(readFileSync(markedPath));
const page=model.getPages()[0];
assert.equal(model.header.version,'2.0');
const [annotation]=model.resolve(page.dict.entries.Annots);
const appearanceRef=model.resolve(annotation).entries.AP.entries.N;
const appearance=model.resolve(appearanceRef);
const resources=appearance.dict.entries.Resources;
const states=resources.entries.ExtGState;
const originalState=states.entries.GS0;
assert.match(appearance.data.toString('latin1'),/\/GS0 gs/u);
const nextObject=model.trailer.entries.Size;
assert.ok(Number.isSafeInteger(nextObject));

function replaceState(value,objects=[]) {
    const nextStates=dict({...states.entries,GS0:value});
    const nextResources=dict({...resources.entries,ExtGState:nextStates});
    const nextAppearance={...appearance,dict:dict({...appearance.dict.entries,Resources:nextResources})};
    const revised=createPdfIncrementalUpdate(model,{objects:[{ref:appearanceRef,value:nextAppearance},...objects]});
    return parsePdfDocumentModel(revised);
}

function redact(document) {
    const options=pdfTextRedactionOptions(document);
    const selected=options.marks.map(mark=>mark.id);
    assert.equal(selected.length,affected.length);
    return createPdfContentRedactedCopy(document,{markIds:selected},environment,canvas);
}

const indirect=ref(nextObject);
const indirectOpacity=redact(replaceState(indirect,[{ref:indirect,value:originalState}]));
const directOpacity=redact(model);
assert.equal(directOpacity.images,2);
assert.equal(indirectOpacity.images,2);
assert.throws(()=>redact(replaceState(null)),/shared PDF image.+visibility could not be verified/u);

const maskRef=ref(nextObject);
const maskGroup={kind:'stream',dict:dict({Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,25,24],
    Group:dict({S:name('Transparency'),CS:name('DeviceRGB')}),Resources:dict({})}),
    data:Buffer.from('.5 g 0 0 25 24 re f','ascii')};
const activeMask=dict({...originalState.entries,SMask:dict({S:name('Luminosity'),G:maskRef})});
assert.throws(()=>redact(replaceState(activeMask,[{ref:maskRef,value:maskGroup}])),
    /shared PDF image.+visibility could not be verified/u);

async function verify(result,label) {
    const path=join(output,label+'.pdf');
    writeFileSync(path,result.bytes);
    execFileSync(qpdf,['--check',path]);
    const reopened=parsePdfDocumentModel(readFileSync(path));
    assert.equal(reopened.xref.revisions.length,1);
    const reopenedPage=reopened.getPages()[0];
    assert.equal(reopenedPage.dict.entries.Annots,undefined);
    const xObjects=reopened.resolve(reopenedPage.resources.entries.XObject).entries;
    const rendered=execFileSync(poppler,['-r','72','-singlefile','-png',path]);
    const image=await canvas.loadImage(rendered),surface=canvas.createCanvas(image.width,image.height);
    const context=surface.getContext('2d');
    context.drawImage(image,0,0);
    const pixel=(x,y)=>[...context.getImageData(x,surface.height-y,1,1).data].slice(0,3);
    writeFileSync(join(output,label+'-poppler.png'),rendered);
    const samples=affected.map(({id,x,y})=>{
        const stream=reopened.resolve(xObjects[id]);
        assert.equal(stream.dict.entries.Filter.value,'FlateDecode');
        assert.equal(stream.dict.entries.DecodeParms,undefined);
        const data=inflateSync(stream.data);
        const sample=(column,row)=>[...data.subarray((row*32+column)*3,(row*32+column)*3+3)];
        const result={redactedRaw:sample(8,8),survivingRaw:sample(24,8),
            redactedPoppler:pixel(x+24,y+64),survivingPoppler:pixel(x+64,y+64)};
        const surviving=record.samples[1];
        assert.deepEqual(result,{redactedRaw:[0,0,0],survivingRaw:surviving,redactedPoppler:[0,0,0],survivingPoppler:surviving});
        return {id,...result};
    });
    for (const swatch of record.swatches.filter(item=>!affected.includes(item))) {
        assert.equal(hash(reopened.resolve(xObjects[swatch.id]).data),swatch.streamSha256);
    }
    return {path,sha256:hash(result.bytes),popplerSha256:hash(rendered),samples};
}

const direct=await verify(directOpacity,'direct-opacity-state');
const referenced=await verify(indirectOpacity,'indirect-opacity-state');
assert.equal(direct.popplerSha256,referenced.popplerSha256);
assert.deepEqual(readFileSync(source),input);
const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1'?readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
writeFileSync(join(output,'redaction.json'),JSON.stringify({treeLock,source,direct,referenced,
    rejected:['unresolved appearance graphics state','active appearance soft mask']},null,2)+'\n');
console.log('Verified native DCT image redaction with direct and indirect opacity states. Ambiguous and active-mask cases fail closed.');
