import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-model-window');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-model-window');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const chrome=process.env.MOKREW_CHROME??'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(file,base=native)=>import(pathToFileURL(join(base,file)).href);
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {readPdfInitialModelSource,snapshotPdfSpecialAnnotation}=await load('document/pdfSpecialAnnotationStructure.js');
const {renderPdfInitialModelView}=await load('model3d/pdfModelPreview.js');
const {createCanvas,DOMMatrix,Image}=createRequire(join(process.cwd(),'package.json'))('@napi-rs/canvas');
const {create}=await load('format.js',join(tree,'node_modules/@mokrew/growth.document.pdf/dist'));
const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
const source=join(fixtures,manifest.filename), bytes=readFileSync(source);
assert.equal(hash(bytes),manifest.sha256);
mkdirSync(output,{recursive:true});

function summary(file) {
    execFileSync(qpdf,['--check',file]);
    const model=parsePdfDocumentModel(readFileSync(file));
    assert.equal(model.header.version,'2.0');
    const page=model.getPages()[0];
    const ref=model.resolve(page.dict.entries.Annots)[0];
    const annotationId=`annot:${ref.objectNumber}:${ref.generationNumber}`;
    const details=snapshotPdfSpecialAnnotation(model,ref,'RichMedia',page);
    assert.equal(details.controls.style,'Windowed');
    assert.deepEqual(details.controls.window,{width:{default:300,min:220,max:360},height:{default:210,min:180,max:270},
        position:{horizontal:'Near',vertical:'Far',x:27,y:21}});
    const asset=details.assets[0];
    assert.equal(asset.format,'STEP');
    const initial=readPdfInitialModelSource(model,annotationId,asset.ref);
    assert.equal(hash(initial.bytes),manifest.assetSha256);
    assert.deepEqual(initial.bytes,readFileSync(join(fixtures,'maintenance-rail.stp')));
    return {annotationId,details,initial};
}

async function state(file,id,expectedTitle) {
    const graph=summary(file);
    await driver.open({id,name:manifest.filename,bytes:readFileSync(file),history:[],cursor:0,cleanCursor:0});
    const snapshot=await driver.project(id,{page:1});
    const annotation=snapshot.annotationIndex[0];
    assert.equal(annotation.id,graph.annotationId);
    assert.deepEqual(annotation.specialized.controls,graph.details.controls);
    const assetRef=graph.details.assets[0].ref;
    const model=await driver.project(id,{view:'model-preview',annotationId:annotation.id,assetRef});
    assert.equal(model.name,expectedTitle);
    assert.equal(model.initialCamera,'document');
    assert.equal(model.projection,'O');
    assert.equal(graph.initial.view.renderingMode,'Wireframe');
    assert.equal(model.renderedPrimitives,9);
    const direct=await renderPdfInitialModelView(graph.initial,{context:async()=>({createCanvas,DOMMatrix,Image})},new AbortController().signal);
    assert.equal(direct.image,model.image);
    writeFileSync(join(output,id+'-model.png'),Buffer.from(model.image,'base64'));
    const poster=execFileSync(poppler,['-r','72','-singlefile','-png',file]);
    writeFileSync(join(output,id+'-poster.png'),poster);
    return {model,annotation,settings:graph.details.controls.window,poster:hash(poster)};
}

function browser(label,annotation,model) {
    const workbench=pathToFileURL(join(tree,'node_modules/@mokrew/workbench/dist/workbench.js')).href;
    const catalog=pathToFileURL(join(tree,'node_modules/@mokrew/growth.web/dist/ui/office-pdf-catalog.js')).href;
    const theme=pathToFileURL(join(tree,'node_modules/@mokrew/growth.web/assets/workbench.css')).href;
    const panels=pathToFileURL(join(tree,'node_modules/@mokrew/growth.web/assets/panels.css')).href;
    const html=join(output,label+'-ui.html');
    writeFileSync(html,`<!doctype html><meta charset="utf-8"><title>mokrew 3D placement proof</title>
<script type="importmap">${JSON.stringify({imports:{'@mokrew/workbench/workbench':workbench}})}</script>
<link rel="stylesheet" href="${theme}">
<link rel="stylesheet" href="${panels}">
<script type="module">
import {showPdfSpecialAnnotations} from ${JSON.stringify(catalog)};
const witness=${JSON.stringify({annotation,model}).replace(/</gu,'\\u003c')};
const must=(value,message)=>{if(!value) throw new Error(message);};
async function run() {
  showPdfSpecialAnnotations({language:'en-US'},[witness.annotation],undefined,undefined,async()=>witness.model);
  const dialog=document.querySelector('dialog[open]');
  must(dialog && !dialog.querySelector('[data-pdf-media-window]'),'No model window before activation');
  dialog.querySelector('button[data-pdf-model-format=STEP]').click();
  await Promise.resolve();
  const windowed=dialog.querySelector('[data-pdf-media-window]'), surface=windowed?.querySelector('[data-pdf-media-surface]');
  const picture=surface?.querySelector('img[data-pdf-model-format=STEP]');
  must(picture && !dialog.querySelector('fieldset img'),'STEP geometry should be in its requested window');
  await picture.decode();
  const rect=surface.getBoundingClientRect();
  must(rect.width===400 && rect.height===280 && rect.left===49 && innerHeight-rect.bottom===41,'Declared dimensions or alignment differ: '+JSON.stringify(rect));
  const canvas=document.createElement('canvas'); canvas.width=picture.naturalWidth; canvas.height=picture.naturalHeight;
  const context=canvas.getContext('2d');
  context.drawImage(picture,0,0);
  const rgba=context.getImageData(0,0,canvas.width,canvas.height).data;
  let ink=0;
  for (let offset=0;offset<rgba.length;offset+=4) if (rgba[offset]<50 && rgba[offset+1]>60 && rgba[offset+2]>100) ink++;
  must(ink>1000,'STEP edge raster is empty');
  must(picture.alt.includes(witness.model.name),'Unexpected active 3D view');
  windowed.querySelector('button[aria-label=Close]').click();
  must(dialog.open && !dialog.querySelector('[data-pdf-media-window]'),'Closing 3D window should preserve the inspector');
  dialog.querySelector('button[data-pdf-model-format=STEP]').click();
  await Promise.resolve();
  must(dialog.querySelectorAll('[data-pdf-media-window]').length===1,'Reopening should produce one model window');
  document.body.dataset.result='passed';
  document.body.dataset.ink=String(ink);
  document.body.dataset.bounds=JSON.stringify([rect.left,rect.width,rect.height,innerHeight-rect.bottom]);
}
run().catch(error=>{document.body.dataset.result='failed';document.body.dataset.error=String(error);});
</script><body></body>
`);
    const args=['--headless','--disable-gpu','--allow-file-access-from-files','--no-first-run','--no-default-browser-check',
        '--window-size=1320,950','--user-data-dir='+join(output,label+'-chrome'),'--virtual-time-budget=2500','--dump-dom',
        pathToFileURL(html).href];
    const content=execFileSync(chrome,args,{encoding:'utf8',timeout:25000,maxBuffer:4*1024*1024,stdio:['ignore','pipe','pipe']});
    const outcome=content.match(/<body[^>]+>/u)?.[0]??'Browser did not report a result';
    assert.ok(/data-result="passed"/u.test(outcome),outcome);
    return {ink:Number(/data-ink="(\d+)"/u.exec(content)[1]),placement:[49,400,280,41]};
}

try {
    const first=await state(source,'original','Top inspection');
    const before=browser('before',first.annotation,first.model);
    const next=first.annotation.specialized.views[1];
    const session=createPdf2DocumentSession(source,bytes);
    const command={kind:'pdf.setRichMediaInitialView',annotationId:first.annotation.id,pageNumber:1,viewRef:next.ref};
    assert.equal(session.apply(command).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const saved=Buffer.from(session.save());
    session.close();
    const reopened=join(output,'native-window-reopened.pdf');
    writeFileSync(reopened,saved);
    const after=await state(reopened,'reopened','Oblique mounting view');
    assert.notEqual(hash(first.model.image),hash(after.model.image));
    assert.equal(after.poster,first.poster);
    assert.deepEqual(after.settings,first.settings);
    const replay=browser('after',after.annotation,after.model);
    assert.deepEqual(replay.placement,before.placement);
    assert.deepEqual(readFileSync(source),bytes);
    const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1' ? readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
        results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),
            version:'2.0',pages:1,renderers:['echo','chromium','poppler'],sourceRender:{...before,view:first.model.name,poster:first.poster},
            reopenedRender:{...replay,view:after.model.name,poster:after.poster}}]},null,2)+'\n');
    console.log('Verified Windowed STEP geometry in Chromium and a native change of initial view after reopen.');
} finally {
    await driver.release();
}
