import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-special-annotations');
const compiled=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??'dist/tree/node_modules/@mokrew/growth.document.pdf');
const {create}=await import(pathToFileURL(join(compiled,'dist','format.js')).href);
const file='pdf-68-passive-media-and-print-annotations.pdf';
mkdirSync(output,{recursive:true});
const oracle=`
from hashlib import sha256
from io import BytesIO
from json import dumps, loads
from sys import argv
from pypdf import PdfReader
import wave
reader=PdfReader(argv[1],strict=True)
annotations=[ref.get_object() for ref in reader.pages[0]['/Annots']]
movie,sound,screen,u3d,prc,step,rich,mark,water,projection,trap=annotations
read_file=lambda spec: spec['/EF']['/UF'].get_data()
legacy=read_file(movie['/Movie']['/F'])
assert legacy.startswith(b'nut/multimedia container')
video=read_file(screen['/A']['/R']['/C']['/D'])
assert video[4:8]==b'ftyp'
audio=read_file(screen['/AA']['/PV']['/R']['/C']['/D'])
with wave.open(BytesIO(audio),'rb') as wav:
    assert (wav.getnchannels(),wav.getframerate(),wav.getnframes())==(1,8000,1000)
models=[u3d['/3DD']['/3DD'].get_data(),prc['/3DD'].get_data(),step['/3DD'].get_data(),read_file(rich['/RichMediaContent']['/Assets']['/Names'][1].get_object())]
assert models[0].startswith(b'U3D\\x00') and models[1].startswith(b'PRC') and models[2].startswith(b'ISO-10303-21;')
assert loads(models[3])['accessors'][0]['count']==3
poster=movie['/Movie']['/Poster'].get_data()
snapshot=rich['/RichMediaContent']['/Views'][0].get_object()['/Snapshot'].get_data()
trap_form=trap['/AP']['/N']['/Active']
print(dumps({'payloads':[sha256(x).hexdigest() for x in [legacy,video,audio,sound['/Sound'].get_data(),*models,poster,snapshot,trap_form.get_data()]],
  'rects':[list(a['/Rect']) for a in annotations], 'names':[str(a['/Subtype']) for a in annotations],
  'states':[str(x) for x in trap['/AnnotStates']], 'trap':str(trap_form['/TrapStyles']),
  'versions':[x.idnum for x in trap['/Version']], 'trapModel':str(trap_form['/PCM']),
  'dimensionType':str(projection['/ExData']['/M3DREF']['/Subtype']), 'lang':str(reader.root_object['/Lang'])}))
`;
function independent(path,stage) {
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,path],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,stage+'-pypdf.json'),result.stdout);
  return JSON.parse(result.stdout);
}
function closeColor(actual,expected) {
  assert.equal(actual[3],255);
  assert.ok(expected.every((value,index)=>Math.abs(actual[index]-value)<=4),JSON.stringify({actual,expected}));
}
const colors=[
  [70,328,[28,129,191]], [205,328,[51,110,110]], [344,328,[41,120,71]],
  [70,252,[115,82,176]], [205,252,[115,82,176]], [344,252,[115,82,176]],
  [70,176,[219,108,45]], [205,176,[51,130,69]], [58,60,[171,122,31]],
  [70,100,[143,59,105]],
];
async function paint(driver,id,stage,trapX) {
  const asset=await driver.render(id,1,new AbortController().signal);
  const png=Buffer.from(asset.bytes);
  writeFileSync(join(output,stage+'-echo.png'),png);
  const image=await loadImage(png);
  const context=createCanvas(image.width,image.height).getContext('2d');
  context.drawImage(image,0,0);
  const pixel=(x,y)=>[...context.getImageData(Math.round(x*image.width/480),Math.round((420-y)*image.height/420),1,1).data];
  for (const [x,y,expected] of colors) closeColor(pixel(x,y),expected);
  closeColor(pixel(trapX,100),[130,71,56]);
  return colors.map(([x,y])=>pixel(x,y));
}
function details(view) {
  const items=view.annotationIndex;
  const find=subtype=>items.find(annotation=>annotation.subtype===subtype).specialized;
  const rich=find('RichMedia');
  assert.equal(rich.assets[0].filename,'triangle.gltf');
  assert.equal(rich.assets[0].format,'glTF');
  assert.equal(rich.configurations[0].instances[0].asset.format,'glTF');
  assert.equal(rich.configurations[0].instances[0].scene,0);
  assert.equal(rich.controls.activation,'XA');
  assert.equal(rich.controls.deactivation,'PI');
  assert.equal(rich.controls.navigation,true);
  assert.equal(rich.controls.toolbar,false);
  assert.deepEqual([rich.controls.view.snapshot.width,rich.controls.view.snapshot.height],[2,2]);
  const screen=find('Screen');
  assert.deepEqual(screen.renditions.map(row=>[row.condition,row.operation,row.rendition.asset.detected]),[['A',0,'MP4'],['PV',0,'WAV']]);
  assert.deepEqual(screen.renditions[0].rendition.controls,{volume:65,controls:true,automatic:false,repeat:2});
  const movie=find('Movie');
  assert.equal(movie.asset.mimeType,'video/x-nut');
  assert.equal(movie.asset.format,undefined);
  assert.equal(movie.asset.embedded,true);
  assert.deepEqual(movie.aspect,[40,24]);
  assert.equal(movie.rotation,90);
  assert.deepEqual([movie.poster.width,movie.poster.height],[2,2]);
  assert.deepEqual(movie.controls,{rate:1.25,volume:0.5,mode:'Repeat',showControls:true,synchronous:false,start:[2,8],duration:[4,8]});
  const sound=find('Sound');
  assert.equal(sound.icon,'Speaker');
  assert.deepEqual([sound.sampleRate,sound.channels,sound.bits,sound.encoding],[8000,1,8,'Raw']);
  assert.equal(sound.stream.embedded,true);
  const three=items.filter(annotation=>annotation.subtype==='3D').map(annotation=>annotation.specialized);
  assert.deepEqual(three.map(item=>item.asset.detected),['U3D','PRC','STEP']);
  assert.deepEqual(three.map(item=>item.initial.name),Array(3).fill('Harbor oblique'));
  assert.deepEqual(three[0].displayBox,[28,225,139,279]);
  assert.deepEqual(three[1].displayBox,[160,222,280,282]);
  assert.deepEqual(three[0].initial.cameraToWorld,[1,0,0,0,1,0,0,0,1,7,4,40]);
  assert.deepEqual(three[0].initial.projection,{type:'P',near:2,far:90,fieldOfView:35});
  assert.equal(three[0].controls.toolbar,true);
  assert.equal(find('PrinterMark').markName,'RegistrationTarget');
  assert.deepEqual(find('Watermark'),{matrix:[1,0,0,1,4,5],horizontal:0.03,vertical:0.08});
  assert.equal(find('Projection').measurementType,'LD3');
  assert.equal(find('Projection').type,'3DM');
  const trap=find('TrapNet');
  assert.deepEqual(trap.annotationStates,[null,'Normal']);
  assert.equal(trap.processColorModel,'DeviceCMYK');
  assert.deepEqual(trap.separationColorNames,['SpotOrange']);
  assert.deepEqual(trap.regions,[{process:'Internal',zone:[0,0,1,0,1,1,0,1]}]);
  assert.equal(trap.styles,'Harbor trap');
  assert.equal(trap.versions.length,1);
  assert.equal(trap.fonts.length,1);
  return items;
}

test('PDF-P273–P281, P299–P309, P311 and R077 inspect native media, paint fallback and print appearances, and preserve all streams after actual annotation placement',async()=>{
  const path=join(fixtures,file);
  const bytes=readFileSync(path);
  const before=independent(path,'before');
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const document=(id,source)=>({id,name:file,bytes:source,history:[],cursor:0,cleanCursor:0});
  await driver.open(document('source',bytes));
  const original=details(await driver.project('source',{page:1}));
  assert.deepEqual(original.map(item=>'/'+item.subtype),before.names);
  const colorsBefore=await paint(driver,'source','before',205);
  assert.deepEqual(Buffer.from(await driver.serialize('source',true)),bytes);
  driver.apply('source',{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:original.at(-1).id,x:296,y:70});
  driver.apply('source',{kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const target=join(output,'pdf-68-special-annotations-native-reopened.pdf');
  writeFileSync(target,await driver.serialize('source',false));
  const after=independent(target,'after');
  const updatedRect=[296,70,416,130];
  assert.deepEqual(after,{...before,lang:'en-GB',rects:[...before.rects.slice(0,-1),updatedRect]});
  await driver.open(document('reopened',readFileSync(target)));
  const reopened=details(await driver.project('reopened',{page:1}));
  assert.deepEqual(reopened.map(item=>item.specialized),original.map(item=>item.specialized));
  assert.deepEqual(reopened.at(-1).rect,updatedRect);
  assert.deepEqual(await paint(driver,'reopened','after',344),colorsBefore);
  await driver.release();
});
