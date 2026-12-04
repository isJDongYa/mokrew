import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';
import UTIF from 'utif';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-process-screen-proof');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pdf/dist', path)).href);
const { create: pdfFormat } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const wasm = process.env.MOKREW_GS_WASM ? (await import(pathToFileURL(resolve(process.env.MOKREW_GS_WASM)).href)).default : undefined;
const digest = value => createHash('sha256').update(value).digest('hex');
const driver = pdfFormat({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, { spawn });

const fixture = join(root, 'arlington-process-screen-proof', 'pdf15-type5-process-screen-proof.pdf');
const original = readFileSync(fixture);
const reopened = join(output, 'pdf15-type5-process-screen-proof-reopened.pdf');
const open = (id, bytes) => driver.open({ id, name:id+'.pdf', bytes, history:[], cursor:0, cleanCursor:0 });
const plate = (id, page, colorant) => driver.project(id, { view:'process-screen-proof', page, colorant });
const command = { kind:'pdf.useDefaultProcessScreen', pageNumber:1, resource:'PressScreen', colorant:'Cyan' };
const expected = (frequency,named) => [{ resource:'PressScreen', frequency, angle:0, named }];
mkdirSync(output,{recursive:true});

function state(model, pageNumber) {
  const page=model.getPages()[pageNumber-1];
  const resources=model.resolve(page.resources.entries.ExtGState);
  return model.resolve(resources.entries.PressScreen);
}

function decodeTiff(bytes) {
  const data=new Uint8Array(bytes).buffer;
  const first = UTIF.decode(data)[0];
  UTIF.decodeImage(data,first);
  return { width:first.width, height:first.height, pixels:UTIF.toRGBA8(first) };
}

async function rasterPng(result) {
  const encoded=Buffer.from(result.image,'base64');
  const image=await loadImage(encoded);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  return {width:image.width,height:image.height,pixels:context.getImageData(0,0,image.width,image.height).data};
}

function countTransitions({width,height,pixels}) {
  assert.deepEqual([width,height],[960,400]);
  let transitions=0;
  for (let y=140;y<240;y++) {
    let previous;
    for(let x=80;x<302;x++) {
      const shade=pixels[(y*width+x)*4];
      assert.ok(shade===0 || shade===255);
      if (previous!==undefined && shade!==previous) transitions++;
      previous=shade;
    }
  }
  return transitions/100;
}

async function ghostscript(source, prefix) {
  const args=['-q','-dSAFER','-dNOPAUSE','-dBATCH','-sDEVICE=tiffsep1','-sCompression=none','-r288'];
  const read=(page,channel,prefix)=>prefix+'-'+page+'('+channel+').tif';
  let raster;
  if (wasm) {
    const mod=await wasm({print:()=>{},printErr:line=>console.error(line)});
    mod.FS.writeFile('/source.pdf',readFileSync(source));
    assert.equal(mod.callMain([...args,'-sOutputFile=/output-%d.tif','/source.pdf']),0);
    raster=(page,channel)=>mod.FS.readFile(read(page,channel,'/output'));
  } else {
    const base=join(output,prefix);
    execFileSync(process.env.MOKREW_GS??'gs',[...args,'-sOutputFile='+base+'-%d.tif',source],{stdio:['ignore','pipe','pipe']});
    raster=(page,channel)=>readFileSync(read(page,channel,base));
  }
  return Object.fromEntries(['Cyan','Black'].map(channel=>[channel,
    [1,2,3].map(page=>decodeTiff(raster(page,channel)))]));
}

await open('before',original);
const dense=await plate('before',1,'Cyan');
const fallback=await plate('before',2,'Cyan');
const black=await plate('before',1,'Black');
assert.deepEqual(dense.screens,expected(53,true));
assert.deepEqual(fallback.screens,expected(21,false));
assert.deepEqual(black.screens,expected(21,false));
assert.equal((await plate('before',3,'Cyan')).image,dense.image);
assert.notEqual(dense.image,fallback.image);
await assert.rejects(plate('before',4,'Cyan'),/超出了过程色色版预览范围/u);
await assert.rejects(plate('before',1,'VermilionBrand'),/请选择青/u);
const nativeMetric={dense:countTransitions(await rasterPng(dense)),fallback:countTransitions(await rasterPng(fallback))};
assert.ok(nativeMetric.dense>2*nativeMetric.fallback && nativeMetric.fallback>15);
assert.throws(()=>driver.apply('before',{...command,pageNumber:2}),/已经使用默认网屏/u);
driver.apply('before',command);
assert.equal((await plate('before',1,'Cyan')).image,fallback.image);
assert.equal(driver.undo('before'),true);
assert.equal((await plate('before',1,'Cyan')).image,dense.image);
assert.equal(driver.redo('before'),true);
const saved=Buffer.from(await driver.serialize('before',false));
assert.deepEqual(saved.subarray(0,original.length),original);
writeFileSync(reopened,saved);
const model=parsePdfDocumentModel(saved);
assert.equal(model.header.version,'1.5');
assert.equal(model.getPages().length,4);
assert.equal(state(model,1).entries.HT.entries.Cyan,undefined);
assert.equal(state(model,3).entries.HT.entries.Cyan.objectNumber,11);
await open('reopened',saved);
assert.equal((await plate('reopened',1,'Cyan')).image,fallback.image);
assert.equal((await plate('reopened',3,'Cyan')).image,dense.image);
assert.equal((await plate('reopened',1,'Black')).image,black.image);
const reference=await ghostscript(fixture,'source');
const edited=await ghostscript(reopened,'reopened');
const gsMetric={dense:countTransitions(reference.Cyan[0]),fallback:countTransitions(reference.Cyan[1])};
assert.ok(gsMetric.dense>2*gsMetric.fallback && gsMetric.fallback>15);
assert.notDeepEqual(reference.Cyan[0].pixels,edited.Cyan[0].pixels);
assert.deepEqual(reference.Cyan[1].pixels,edited.Cyan[0].pixels);
assert.deepEqual(reference.Cyan[2].pixels,edited.Cyan[2].pixels);
assert.deepEqual(reference.Black[0].pixels,edited.Black[0].pixels);
for(const [name,picture] of Object.entries({dense,fallback,black})) writeFileSync(join(output,name+'.png'),Buffer.from(picture.image,'base64'));
const record={ status:'verified',source:fixture,sourceSha256:digest(original),reopened,reopenedSha256:digest(saved),version:'1.5',pages:4,
  renderers:['mokrew','Ghostscript tiffsep1'],edit:'native page-local Type 5 Cyan screen fallback',nativeMetric,gsMetric,
  limitation:'Process plates using the Round Type 1 pattern and supported DeviceCMYK rectangle content' };
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:digest(readFileSync(join(tree,'tree-lock.json'))),
  files:1,verified:1},results:[record]},null,2)+'\n');
console.log('Type 5 Cyan screen rendered, saved and reopened; Echo/Ghostscript transitions:', nativeMetric, gsMetric);
