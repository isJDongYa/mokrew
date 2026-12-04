import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-output-proof');
const compiled=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??'dist/tree/node_modules/@mokrew/growth.document.pdf');
const {create}=await import(pathToFileURL(join(compiled,'dist','format.js')).href);
const file='pdf-66-selected-output-profile-press-proof.pdf';
mkdirSync(output,{recursive:true});
const oracle=`
from io import BytesIO
from json import dumps
from sys import argv
from PIL import Image,ImageCms
from pypdf import PdfReader
reader=PdfReader(argv[1],strict=True)
expected={}
for n,item in enumerate([reader.root_object,*reader.pages]):
    for intent in item.get('/OutputIntents',[]):
        prof=intent.get_object()['/DestOutputProfile'].get_data()
        profile=ImageCms.ImageCmsProfile(BytesIO(prof))
        original=Image.new('RGB',(1,1),(84,140,184))
        result=ImageCms.profileToProfile(original,profile,ImageCms.createProfile('sRGB'),renderingIntent=1,outputMode='RGB')
        key='output-intent:'+('page:'+str(n)+':' if n else '')+str(intent.idnum)+':'+str(intent.generation)
        expected[key]=result.getpixel((0,0))
print(dumps(expected))
`;
function independent(path,stem) {
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,path],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,stem+'-pillow-lcms.json'),result.stdout);
  return JSON.parse(result.stdout);
}
function assertClose(actual,expected) {
  assert.ok(actual.every((value,index)=>Math.abs(value-expected[index])<=4),JSON.stringify({actual,expected}));
}
async function points(image) {
  const pixels=await loadImage(image);
  const context=createCanvas(pixels.width,pixels.height).getContext('2d');
  context.drawImage(pixels,0,0);
  return [100,290].map(x=>[...context.getImageData(Math.round(x*pixels.width/420),Math.round(130*pixels.height/300),1,1).data].slice(0,3));
}

test('PDF-E263 chooses each embedded output profile, proofs native vector and RGB image content, and preserves output after a native edit',async()=>{
  const path=join(fixtures,file);
  const bytes=readFileSync(path);
  const expected=independent(path,'before');
  assert.ok(Math.abs(expected['output-intent:8:0'][0]-expected['output-intent:9:0'][0])>40);
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const document=(id,source)=>({id,name:file,bytes:source,history:[],cursor:0,cleanCursor:0});
  await driver.open(document('source',bytes));
  const proof=async (doc,page,outputIntent) => {
    const result=await driver.project(doc,{view:'output-proof',page,outputIntent});
    assert.equal(result.page,page);
    assert.equal(result.total,2);
    assert.equal(result.profile.id,outputIntent);
    const image=Buffer.from(result.image,'base64');
    const found=await points(image);
    for (const sample of found) assertClose(sample,expected[outputIntent]);
    return image;
  };
  const before=new Map();
  for (const [page,id] of [[1,'output-intent:8:0'],[1,'output-intent:9:0'],[2,'output-intent:page:2:10:0']]) {
    const image=await proof('source',page,id);
    before.set(id,image);
    writeFileSync(join(output,`proof-before-${id.split(':').at(-2)}.png`),image);
  }
  await assert.rejects(()=>proof('source',1,'output-intent:page:2:10:0'),/no supported embedded ICC/u);
  assert.deepEqual(Buffer.from(await driver.serialize('source',true)),bytes);
  driver.apply('source',{kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const after=Buffer.from(await driver.serialize('source',false));
  const target=join(output,'pdf-66-native-proof-reopened.pdf');
  writeFileSync(target,after);
  assert.deepEqual(after.subarray(0,bytes.length),bytes);
  assert.deepEqual(independent(target,'after'),expected);
  await driver.open(document('reopened',after));
  for (const [page,id] of [[1,'output-intent:8:0'],[1,'output-intent:9:0'],[2,'output-intent:page:2:10:0']]) {
    const image=await proof('reopened',page,id);
    assert.deepEqual(image,before.get(id));
    writeFileSync(join(output,`proof-after-${id.split(':').at(-2)}.png`),image);
  }
  await driver.release();
});
