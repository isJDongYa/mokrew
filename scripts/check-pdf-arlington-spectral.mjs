import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const directory=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-spectral-data');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-spectral-data');
const schemaDir=process.argv[4];
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const manifest=JSON.parse(readFileSync(join(directory,'manifest.json'),'utf8'));
const spots=manifest.shots;
mkdirSync(output,{recursive:true});
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(path,base=runtime)=>import(pathToFileURL(join(base,path)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {decodePdfStreamData}=await load('filters/pdfFilters.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',join(tree,'node_modules/@mokrew/document/dist/canvas'));
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const display={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},'mokrew.trait.environment.module':{createRequire},
}[id])};
const path=join(directory,manifest.filename);
const pdf=readFileSync(path);
assert.equal(hash(pdf),manifest.sha256);

const schema=join(output,'combined-cxf-schema.xsd');
if (schemaDir) {
  const core=resolve(schemaDir,'CxF3_Core.xsd');
  const spot=resolve(schemaDir,'ISO17972-4_CxFX-4_schema.xsd');
  assert.equal(hash(readFileSync(core)),manifest.schema.coreSha256);
  assert.equal(hash(readFileSync(spot)),manifest.schema.spotSha256);
  writeFileSync(schema,`<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema">
    <xs:import namespace="http://colorexchangeformat.com/CxF3-core" schemaLocation="${pathToFileURL(core).href}"/>
    <xs:import namespace="http://colorexchangeformat.com/CxF3-SpotInkCharacterisation" schemaLocation="${pathToFileURL(spot).href}"/>
  </xs:schema>\n`);
}
for (const {code,cxfSha256,samples} of spots) {
  const path=join(directory,code+'.cxf');
  const sidecar=readFileSync(path);
  assert.equal(hash(sidecar),cxfSha256);
  const xml=sidecar.toString('utf8');
  assert.equal(samples.length,36);
  assert.ok(xml.includes('SpotInkName="'+code+'"'));
  assert.ok(xml.includes('TintLevel="100"'));
  assert.ok(xml.includes('>'+samples.join(' ')+'</ReflectanceSpectrum>'));
  if (schemaDir) execFileSync('/usr/bin/xmllint',['--nonet','--noout','--schema',schema,path]);
}

async function prove(where,bytes,label) {
  const model=parsePdfDocumentModel(bytes);
  assert.equal(model.header.version,manifest.version);
  const reference=model.resolve(model.catalog.entries.OutputIntents)[0];
  const spectralOutput=model.resolve(model.resolve(reference).entries.SpectralData).entries;
  assert.deepEqual(Object.keys(spectralOutput),spots.map(({code})=>code));
  for (const {code,cxfSha256} of spots) {
    const resolved=model.resolve(spectralOutput[code]);
    assert.equal(spectralOutput[code].kind,'ref');
    const xml=decodePdfStreamData(resolved.data,resolved.dict);
    assert.equal(hash(xml),cxfSha256);
    const sep=model.getPages()[0].resources.entries.ColorSpace.entries[code];
    assert.equal(sep[1].value,code);
  }
  execFileSync(process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf'),['--check',where]);
  const reader=createPdfPreviewDocumentSource(where,bytes,{environmentBonds});
  const preview=await reader.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
  const surface=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas:surface,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime:display});
  const outputs={echo:surface.toBuffer('image/png'),poppler:execFileSync(process.env.MOKREW_PDFTOPPM??'pdftoppm',['-r','72','-singlefile','-png',where])};
  for (const [kind,png] of Object.entries(outputs)) {
    const image=await loadImage(png);
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    spots.forEach(({displayRgb},i)=>{
      const rgb=[...context.getImageData(45+190*i,110,1,1).data].slice(0,3);
      const expected=displayRgb.slice(1).match(/../g).map(part=>parseInt(part,16));
      assert.ok(rgb.every((value,index)=>Math.abs(value-expected[index])<=6),JSON.stringify({kind,rgb,expected}));
    });
    writeFileSync(join(output,label+'-'+kind+'.png'),png);
  }
  return Object.fromEntries(Object.entries(outputs).map(([variant,bytes])=>[variant,hash(bytes)]));
}
const original=await prove(path,pdf,'original');
const session=createPdf2DocumentSession(path,pdf,{environmentBonds});
assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:'Reviewed spot ink swatches'}}).changed,true);
assert.equal(session.undo(),true);
assert.equal(session.redo(),true);
const edited=Buffer.from(session.save());
session.close();
const reopened=join(output,'spectral-native-reopened.pdf');
writeFileSync(reopened,edited);
assert.deepEqual(await prove(reopened,edited,'reopened'),original);
writeFileSync(join(output,'results.json'),JSON.stringify({sampleSha256:hash(pdf),version:manifest.version,
  reopenedSha256:hash(edited),renderedSwatches:original,checkedOfficialSchemas:Boolean(schemaDir)},null,2)+'\n');
console.log('Verified matched CxF/X-4b streams, visible spot swatches and native AST save/reopen.');
