import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-3d-preview');
const compiled=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??'dist/tree/node_modules/@mokrew/growth.document.pdf');
const {create}=await import(pathToFileURL(join(compiled,'dist','format.js')).href);
const name='pdf-81-initial-gltf-and-step-geometry.pdf';
mkdirSync(output,{recursive:true});
const oracle=`
from hashlib import sha256
from json import dumps,loads
from struct import unpack_from
from sys import argv
from pypdf import PdfReader
reader=PdfReader(argv[1],strict=True)
front,side,step=[item.get_object() for item in reader.pages[0]['/Annots']]
asset=front['/RichMediaContent']['/Assets']['/Names'][1].get_object()['/EF']['/UF'].get_data()
assert asset[:4]==b'glTF' and unpack_from('<I',asset,4)[0]==2
size=unpack_from('<I',asset,12)[0]
assert len(loads(asset[20:20+size])['meshes'][0]['primitives'])==2
vertices=unpack_from('<18f',asset,28+size)
assert vertices[:9]==(-8,-5,0,8,-5,0,-8,6,0)
wire=step['/3DD'].get_data()
assert wire.count(b'POLYLINE')==2
cams=[item['/RichMediaSettings']['/Activation']['/View'] for item in (front,side)]+[step['/3DD']['/VA'][0].get_object()]
print(dumps({'glb':sha256(asset).hexdigest(),'step':sha256(wire).hexdigest(),'cameras':[[item['/XN'],list(item['/C2W']),item['/P']['/Subtype']] for item in cams]}))
`;
function inspect(file,phase) {
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,file],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,phase+'-pypdf.json'),result.stdout);
  return JSON.parse(result.stdout);
}
async function colors(rendered) {
  const bitmap=await loadImage(Buffer.from(rendered.image,'base64'));
  assert.deepEqual([bitmap.width,bitmap.height],[538,430]);
  const ctx=createCanvas(bitmap.width,bitmap.height).getContext('2d');
  ctx.drawImage(bitmap,0,0);
  let red=0,blue=0,wire=0;
  const image=ctx.getImageData(0,0,bitmap.width,bitmap.height).data;
  for(let i=0;i<image.length;i+=4) {
    if(image[i]>130 && image[i]>image[i+1]+70 && image[i]>image[i+2]+60) red++;
    if(image[i+2]>160 && image[i+2]>image[i]+85 && image[i+2]>image[i+1]+40) blue++;
    if(image[i]<50 && image[i+1]>65 && image[i+1]<120 && image[i+2]>115 && image[i+2]<170) wire++;
  }
  return {red,blue,wire,pixel:(x,y)=>Array.from(ctx.getImageData(x,y,1,1).data)};
}

test('PDF-R078 renders actual embedded GLB and STEP geometry from the document-selected view after native AST save and reopen',async()=>{
  const source=join(fixtures,name);
  const bytes=readFileSync(source);
  const oracle=inspect(source,'before');
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const document=(id,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
  await driver.open(document('source',bytes));
  async function previews(id,phase) {
    const view=await driver.project(id,{page:1});
    const results=[];
    for(const [i,annotation] of view.annotationIndex.entries()) {
      const special=annotation.specialized;
      const asset=special.asset??special.assets[0];
      const result=await driver.project(id,{view:'model-preview',annotationId:annotation.id,assetRef:asset.ref});
      assert.equal(result.name,oracle.cameras[i][0]);
      assert.equal('/'+result.projection,oracle.cameras[i][2]);
      assert.equal(result.initialCamera,'document');
      assert.equal(result.renderedPrimitives,i===2?5:2);
      writeFileSync(join(output,`view-${phase}-${i}.png`),Buffer.from(result.image,'base64'));
      results.push(result);
    }
    assert.equal(results.length,3);
    const [front,side,step]=await Promise.all(results.map(colors));
    assert.ok(front.red>7_000 && front.blue>15_000,JSON.stringify(front));
    assert.ok(side.blue<8 && side.red>2_000,JSON.stringify(side));
    assert.ok(step.wire>1_000 && step.blue===0,JSON.stringify(step));
    assert.deepEqual(step.pixel(269,295),[26,87,135,255]);
    return results;
  }
  const before=await previews('source','before');
  await assert.rejects(()=>driver.project('source',{view:'model-preview',annotationId:'annot:1:0',assetRef:'1:0'}),/没有可预览/u);
  driver.apply('source',{kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const target=join(output,'pdf-81-model-views-native-reopened.pdf');
  writeFileSync(target,await driver.serialize('source',false));
  assert.deepEqual(inspect(target,'after'),oracle);
  await driver.open(document('reopened',readFileSync(target)));
  assert.deepEqual(await previews('reopened','after'),before);
  await driver.release();
});
