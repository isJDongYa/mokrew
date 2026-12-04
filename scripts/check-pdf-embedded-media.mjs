import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-embedded-media');
const compiled=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??'dist/tree/node_modules/@mokrew/growth.document.pdf');
const {create}=await import(pathToFileURL(join(compiled,'dist','format.js')).href);
const file='pdf-70-embedded-audio-and-video.pdf';
const names=['clip-70-harbor.mp4','clip-70-harbor.wav'];
const mimes=['video/mp4','audio/wav'];
mkdirSync(output,{recursive:true});
const oracle=`
from hashlib import sha256
from json import dumps
from pathlib import Path
from sys import argv
from pypdf import PdfReader
reader=PdfReader(argv[1],strict=True)
annotations=reader.pages[0]['/Annots']
assert len(annotations)==2
results=[]
for pointer in annotations:
    annot=pointer.get_object()
    assert annot['/Subtype']=='/Screen' and '/AA' not in annot
    action=annot['/A']
    assert action['/S']=='/Rendition' and action['/OP']==0 and action.raw_get('/AN').idnum==pointer.idnum
    rendition=action['/R']
    assert not rendition['/P']['/MH']['/A'].value and rendition['/P']['/MH']['/C'].value
    clip=rendition['/C']
    assert clip['/S']=='/MCD'
    spec=clip['/D']
    asset=spec['/EF']['/UF']
    assert asset['/Type']=='/EmbeddedFile' and asset['/Subtype']=='/'+clip['/CT']
    bytes_=asset.get_data()
    assert asset['/Params']['/Size']==len(bytes_)
    assert annot['/AP']['/N']['/Subtype']=='/Form'
    name=str(spec['/UF'])
    Path(argv[2], 'extracted-'+name).write_bytes(bytes_)
    results.append({'name':name,'mime':str(clip['/CT']),'sha256':sha256(bytes_).hexdigest(),'rect':list(annot['/Rect'])})
print(dumps(results))
`;
const files=names.map(name=>readFileSync(join(fixtures,name)));
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const independent=path=>{
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,path,output],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,'pypdf-extracted-streams.json'),result.stdout);
  return JSON.parse(result.stdout);
};
function probe(name) {
  const result=spawnSync('ffprobe',['-v','error','-show_entries','stream=codec_name,codec_type,width,height,sample_rate','-of','json',join(output,'extracted-'+name)],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,'ffprobe-'+name+'.json'),result.stdout);
  return JSON.parse(result.stdout).streams[0];
}

test('PDF-E101 E102 R076 save native local audio and video containers and reopen exact playable streams',async()=>{
  const bytes=readFileSync(join(fixtures,file));
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const source=(id,bytes)=>({id,name:file,bytes,history:[],cursor:0,cleanCursor:0});
  await driver.open(source('source',bytes));
  const initial=await driver.project('source',{page:1});
  assert.deepEqual(initial.annotationIndex,[]);
  const command=(i,data=files[i])=>({kind:'pdf.addEmbeddedMedia',pageNumber:1,mediaKind:i===0?'video':'audio',filename:names[i],mimeType:mimes[i],
    x:30+i*200,y:230,width:160,height:90,dataBase64:data.toString('base64')});
  assert.throws(()=>driver.apply('source',command(0,files[1])),/支持/u);
  driver.apply('source',command(0));
  driver.apply('source',command(1));
  const status=await driver.project('source',{page:1});
  assert.deepEqual(status.annotationIndex.map(row=>row.subtype),['Screen','Screen']);
  const pcm=status.annotationIndex[1].specialized.renditions[0].rendition.asset.playback.resourceId;
  assert.equal(driver.undo('source'),true);
  assert.equal(await driver.asset('source',pcm),undefined);
  assert.equal(driver.redo('source'),true);
  const readResources=async id=>{
    const view=await driver.project(id,{page:1});
    assert.deepEqual(view.annotationIndex.map(row=>row.subtype),['Screen','Screen']);
    const assets=view.annotationIndex.map(row=>row.specialized.renditions[0].rendition.asset);
    for (const [i,asset] of assets.entries()) {
      assert.equal(asset.filename,names[i]);
      assert.equal(asset.playback.mimeType,mimes[i]);
      const loaded=await driver.asset(id,asset.playback.resourceId);
      assert.equal(loaded.mimeType,mimes[i]);
      assert.deepEqual(Buffer.from(loaded.bytes),files[i]);
    }
    assert.equal(await driver.asset(id,'embedded-media:1:0'),undefined);
  };
  await readResources('source');
  const target=join(output,'pdf-70-native-media-reopened.pdf');
  writeFileSync(target,await driver.serialize('source',false));
  assert.deepEqual(independent(target),names.map((name,i)=>({name,mime:mimes[i],sha256:hash(files[i]),rect:[30+i*200,230,190+i*200,320]})));
  assert.deepEqual(probe(names[0]),{codec_name:'h264',codec_type:'video',width:96,height:64});
  assert.deepEqual(probe(names[1]),{codec_name:'pcm_s16le',codec_type:'audio',sample_rate:'16000'});
  await driver.open(source('reopened',readFileSync(target)));
  await readResources('reopened');
  const image=Buffer.from((await driver.render('reopened',1,new AbortController().signal)).bytes);
  writeFileSync(join(output,'native-media-static-appearances.png'),image);
  const raster=await loadImage(image);
  const ctx=createCanvas(raster.width,raster.height).getContext('2d');
  ctx.drawImage(raster,0,0);
  for (const [x,rgb] of [[50,[31,66,110]],[250,[41,92,97]]]) {
    const pixel=ctx.getImageData(Math.round(x*raster.width/480),Math.round((420-244)*raster.height/420),1,1).data;
    assert.ok(rgb.every((channel,i)=>Math.abs(channel-pixel[i])<=3),JSON.stringify([...pixel]));
    assert.equal(pixel[3],255);
  }
  await driver.release();
});
