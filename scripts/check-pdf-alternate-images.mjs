import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, ImageData, Path2D, loadImage } from '@napi-rs/canvas';

const fixtureFolder=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-alternate-image-selection');
const output=resolve(process.argv[3]??'dist/test-results/pdf-alternate-image-selection');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew');
const load=(name,path)=>import(pathToFileURL(join(pkg,name,'dist',path)).href);
const {create:pdfFormat}=await load('growth.document.pdf','format.js');
const {parsePdfDocumentModel}=await load('growth.document.pdf','engine/pdfRuntime/document/pdfDocumentModel.js');
const {renderPdfPageToCanvas}=await load('document','canvas/pdfCanvasDevice.js');
const {replacePdfImageUrls}=await load('document','canvas/images.js');
const format=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const open=(id,bytes)=>format.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const colors={blue:[28,89,144],green:[17,141,84],yellow:[231,162,21],red:[194,39,66],blank:[255,255,255]};
const pointXs=[36,99,161,225];
const nativeLayer='ocg:13:0';
const outcomes={
  '2.0':{initial:[['green','blank','blue','blue'],['red','blank','blue','blue']],
    edited:[['yellow','blank','blue','blue'],['red','blank','blue','blue']]},
  '1.7':{initial:[['blue','green','blue','blue'],['red','green','blue','blue']],
    edited:[['blue','yellow','blue','blue'],['red','yellow','blue','blue']]},
};
mkdirSync(output,{recursive:true});

function pixels(canvas) {
  const context=canvas.getContext('2d');
  return pointXs.map(x=>[...context.getImageData(x,38,1,1).data].slice(0,3));
}
async function render(id,print) {
  const preview=await format.project(id,{page:1,print});
  const page=await replacePdfImageUrls(preview.pages[0],async idResource=>{
    const resource=await format.asset(id,idResource);
    assert.equal(resource.mimeType,'image/png');
    return 'data:image/png;base64,'+Buffer.from(resource.bytes).toString('base64');
  });
  const canvas=createCanvas(262,82);
  await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale:1,browserRuntime});
  const context=canvas.getContext('2d');
  context.globalCompositeOperation='destination-over';
  context.fillStyle='#fff';
  context.fillRect(0,0,canvas.width,canvas.height);
  return {colors:pixels(canvas),png:canvas.toBuffer('image/png')};
}
const paths=(version,edited)=>join(output,`reference-${version}-${edited?'saved':'initial'}`);
const referenceCode=`
import pikepdf,sys
source,output,version,stage=sys.argv[1:]
with pikepdf.open(source) as pdf:
 objects=pdf.pages[0].Resources.XObject
 c=pdf.Root.OCProperties.D
 assert objects.A.Alternates[1].OC.objgen==(13,0)
 assert objects.A.Alternates[2].OC.objgen==(14,0)
 assert objects.A.Alternates[3].DefaultForPrinting
 assert objects.B.OC.objgen==(15,0) and objects.C.OC.objgen==(14,0)
 if version=='2.0': assert objects.A.Alternates[1].Image.OC.objgen==(15,0)
 assert 13 in [group.objgen[0] for group in c.OFF] if stage=='saved' else 13 not in [group.objgen[0] for group in c.OFF]
 selected=objects.A.Alternates[2 if stage=='saved' else 1].Image.objgen
 printed=objects.A.Alternates[3].Image.objgen
 # Explicit reference expansion of the version-specific ISO expected decisions.
 # The rasterizer only paints the rewritten ordinary PDF image resources.
 for mode in ['view','print']:
  with pikepdf.open(source) as explicit:
   xobjects=explicit.pages[0].Resources.XObject
   base=objects.A.objgen
   b=objects.B.objgen
   c=objects.C.objgen
   d=objects.D.objgen
   ids=[(printed if mode=='print' else selected) if version=='2.0' else (printed if mode=='print' else base),
        None if version=='2.0' else selected,c,d]
   for key,ref in zip(('/A','/B','/C','/D'),ids):
    if ref is None:
     del xobjects[key]
     commands=explicit.pages[0].Contents.read_bytes()
     explicit.pages[0].Contents.write(commands.replace(b'q 52 0 0 58 74 12 cm /B Do Q\\n',b''))
     continue
    image=explicit.get_object(ref)
    for tag in ('/Alternates','/OC'):
     if tag in image: del image[tag]
    xobjects[key]=image
   del explicit.Root.OCProperties
   explicit.save(output+'-'+mode+'.pdf',min_version=version)
`;
async function poppler(file) {
  const png=execFileSync('pdftoppm',['-r','72','-singlefile','-png',file],{stdio:['ignore','pipe','pipe']});
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return pixels(canvas);
}
async function reference(file,version,edited) {
  const python=process.env.MOKREW_PIKEPDF_PYTHON;
  if (!python) throw new Error('Set MOKREW_PIKEPDF_PYTHON to Python with pikepdf installed.');
  const prefix=paths(version,edited);
  execFileSync(python,['-c',referenceCode,file,prefix,version,edited?'saved':'initial'],{stdio:['ignore','pipe','pipe']});
  return Promise.all(['view','print'].map(mode=>poppler(prefix+'-'+mode+'.pdf')));
}
const reports=[];
for (const [version,suffix] of [['2.0','20'],['1.7','17']]) {
  const filename='pdf'+suffix+'-alternate-image-selection.pdf';
  const source=join(fixtureFolder,filename);
  const id='original-'+suffix;
  const original=readFileSync(source);
  await open(id,original);
  const originalProjection=await format.project(id,{page:1});
  assert.ok(originalProjection.optionalContent.groups.some(group=>group.id===nativeLayer && group.name==='Green survey overlay'));
  const initialRasters=await Promise.all([render(id,false),render(id,true)]);
  const initialColors=outcomes[version].initial.map(row=>row.map(color=>colors[color]));
  assert.deepEqual(initialRasters.map(item=>item.colors),initialColors);
  assert.deepEqual(await reference(source,version,false),initialColors);

  format.apply(id,{kind:'pdf.setOptionalContentGroupVisibility',groupId:nativeLayer,visible:false});
  const expected=outcomes[version].edited.map(row=>row.map(color=>colors[color]));
  assert.deepEqual((await render(id,false)).colors,expected[0]);
  assert.equal(format.undo(id),true);
  assert.deepEqual((await render(id,false)).colors,initialColors[0]);
  assert.equal(format.redo(id),true);
  const saved=Buffer.from(await format.serialize(id,false));
  assert.deepEqual(saved.subarray(0,original.length),original);
  const reopened=join(output,filename.replace('.pdf','-reopened.pdf'));
  writeFileSync(reopened,saved);
  const model=parsePdfDocumentModel(saved);
  assert.equal(model.header.version,version);
  const resources=model.resolve(model.getPages()[0].resources.entries.XObject);
  assert.equal(model.resolve(resources.entries.A).dict.entries.Alternates.objectNumber,16);
  assert.equal(model.resolve(resources.entries.B).dict.entries.OC.objectNumber,15);
  const reopenedId='reopened-'+suffix;
  await open(reopenedId,saved);
  const savedRasters=await Promise.all([render(reopenedId,false),render(reopenedId,true)]);
  assert.deepEqual(savedRasters.map(item=>item.colors),expected);
  assert.deepEqual(await reference(reopened,version,true),expected);
  for (const [index,mode] of ['view','print'].entries()) {
    writeFileSync(join(output,'pdf'+suffix+'-'+mode+'-initial.png'),initialRasters[index].png);
    writeFileSync(join(output,'pdf'+suffix+'-'+mode+'-reopened.png'),savedRasters[index].png);
  }
  reports.push({status:'verified',source,sourceSha256:sha(original),reopened,reopenedSha256:sha(saved),version,pages:1,
    renderers:['mokrew View and Print','Poppler raster of pikepdf explicit ISO reference PDF'],
    edit:'native OCG state governing alternate image selection',initial:initialColors,edited:expected,
    directPoppler:{initial:await poppler(source),edited:await poppler(reopened)}});
}
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:reports.length,verified:reports.length},results:reports},null,2)+'\n');
console.log('AlternateImage.OC verified in native View and Print, after native layer save/reopen, and by explicit ISO reference raster.');
