/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {installed} from '../document-check.mjs';
import {canvas} from './support/raster.mjs';
import {engine, fixtures, out as output, sample} from './support/runtime.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import * as cryptography from 'node:crypto';
import * as files from 'node:fs';
import * as modules from 'node:module';
import {join} from 'node:path';
import {test} from 'node:test';
import {deflateSync} from 'node:zlib';

const { createCanvas, loadImage } = canvas;

const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSourceFromModel, readPdfDocumentModel } = await engine('pdfEngine');
const { decodePdfStreamDataWithDiagnostics } = await engine('filters/pdfFilters');
const { createPdfImageEncodingContext } = await engine('content/pdfStreamContexts');
const { decodePdfEmbeddedStreamData } = await engine('filters/pdfEmbeddedStreamData');
const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const path = filename => join(fixtures,filename);

const fixture = 'comparison-38-native-image-filters.pdf';
const damaged = 'comparison-38-damaged-image-filters.pdf';
const damagedText = 'comparison-38-damaged-data-filters.pdf';
const encrypted = 'comparison-34-r6-explicit-crypt-filters.pdf';
const packages = {
  'mokrew.trait.environment.cryptography':cryptography,
  'mokrew.trait.environment.filesystem':files,
  'mokrew.trait.environment.module':modules,
};
const environmentBonds = {requireById:id=>packages[id]};
const inspect = (file,model) => readPdfDocumentModel(file,model,{environmentBonds});
const source = (file,model) => createPdfPreviewDocumentSourceFromModel(file,model,{environmentBonds});

const imageCodecs = [
  {key:'6 0',name:'DCTDecode',width:64,height:40,damaged:/JPEG image|Invalid JPEG/u},
  {key:'7 0',name:'JPXDecode',width:64,height:40,damaged:/JPEG 2000 image/u},
  {key:'8 0',name:'CCITTFaxDecode',width:64,height:40,damaged:/Truncated CCITT Fax raster/u},
  {key:'9 0',name:'JBIG2Decode',width:399,height:400,damaged:/Truncated JBIG2 segment header/u},
];
const registry = [
  ['ASCIIHexDecode','pdf-37-hybrid-reference-and-filter-pipeline.pdf',6,/Invalid hexadecimal digit/u],
  ['ASCII85Decode','pdf-37-hybrid-reference-and-filter-pipeline.pdf',7,/requires at least two digits/u],
  ['LZWDecode','pdf-37-hybrid-reference-and-filter-pipeline.pdf',7,/before end-of-data/u],
  ['FlateDecode','pdf-37-hybrid-reference-and-filter-pipeline.pdf',9,/incorrect data check/u],
  ['RunLengthDecode','pdf-37-hybrid-reference-and-filter-pipeline.pdf',8,/literal run is truncated/u],
  ['BrotliDecode','comparison-38-brotli-extension-registry.pdf',5,/unexpected end/u],
];

async function inspectRasters(file,model) {
  const document = await inspect(file,model);
  const operations = document.pages[0].renderOps.filter(op=>op.type==='drawImage');
  assert.deepEqual(operations.map(({resourceId,width,height})=>[resourceId,width,height]),[
    ...imageCodecs.map(({key,width,height},index)=>['pdf-image:'+key.replace(' ',':')+':1:I'+index,width,height]),
    ['pdf-image:11:0:1:I4',399,400],
  ]);
  const reader = source(file,model);
  return Promise.all(operations.map(op=>reader.readImageResourceBuffer(op.resourceId)));
}

test('PDF-P160–P164 renders all four image filters including two JBIG2 images sharing one indirect symbol stream',async()=>{
  const original = sample(fixture);
  const session = createPdf2DocumentSession(fixture,original);
  const model = session.ast().model;
  const globals = model.objects.get('10 0').value;
  assert.ok(globals.data.length > 30);
  for (const key of ['9 0','11 0']) {
    const ref = model.objects.get(key).value.dict.entries.DecodeParms.entries.JBIG2Globals;
    assert.deepEqual(ref,{kind:'ref',objectNumber:10,generationNumber:0});
  }
  const rendered = await inspectRasters(fixture,model);
  const pixels = [];
  for (const [{width,height},{buffer,mimeType}] of imageCodecs.map((item,index)=>[item,rendered[index]])) {
    assert.equal(mimeType,'image/png');
    const canvas = createCanvas(width,height);
    const context = canvas.getContext('2d');
    const raster = await loadImage(buffer);
    assert.deepEqual([raster.width,raster.height],[width,height]);
    context.drawImage(raster,0,0);
    pixels.push(context.getImageData(0,0,width,height).data);
  }
  const color = (image,x,y,width) => Array.from(image.subarray((y*width+x)*4,(y*width+x)*4+3));
  for (const image of pixels.slice(0,2)) {
    assert.ok(color(image,9,8,64).every((value,index)=>Math.abs(value-[29,78,145][index])<=3));
    assert.ok(color(image,60,35,64).every((value,index)=>Math.abs(value-[182,48,49][index])<=3));
  }
  assert.deepEqual(color(pixels[2],7,22,64),[255,255,255]);
  assert.deepEqual(color(pixels[2],31,22,64),[0,0,0]);
  assert.deepEqual(color(pixels[3],0,0,399),[255,255,255],'PDFium JBIG2 output uses the declared DeviceGray polarity');
  assert.ok(pixels[3].filter((value,index)=>index % 4===0 && value===0).length > 1000,'decoded JBIG2 symbol is not a blank image');
  assert.deepEqual(rendered[3].buffer,rendered[4].buffer);
  session.apply({kind:'pdf.setMetadata',values:{Title:'Canal image filter native update'}});
  const saved = session.serialize();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const target = join(output,'native-image-filters-reopened.pdf');
  files.writeFileSync(target,saved);
  const reopened = createPdf2DocumentSession(target,files.readFileSync(target));
  assert.equal((await inspect(target,reopened.ast().model)).documentInfo.Title,'Canal image filter native update');
  const again = await inspectRasters(target,reopened.ast().model);
  assert.deepEqual(again.map(item=>item.buffer),rendered.map(item=>item.buffer));
  const render = (from,name) => {
    const prefix = join(output,name);
    execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-f','1','-singlefile','-r','72','-png',from,prefix]);
    return files.readFileSync(prefix+'.png');
  };
  assert.deepEqual(render(target,'pdf-codec-saved-independent'),render(path(fixture),'pdf-codec-source-independent'));
});

test('JBIG2 shared symbols decode identically with optional page and dictionary headers', () => {
  const {objects} = parsePdfDocumentModel(sample(fixture));
  const shared = objects.get('10 0');
  const headers = [
    Buffer.alloc(0),
    Buffer.from('974a42320d0a1a0a03', 'hex'), // Sequential, page count unknown.
    Buffer.from('974a42320d0a1a0a0100000001', 'hex'),
  ];
  for (const key of ['9 0', '11 0']) {
    const image = objects.get(key).value;
    const expected = createPdfImageEncodingContext(objects).decodeStream(image);
    assert.ok(expected.some(byte => byte !== 255), 'the symbol dictionary must paint ink');
    for (const header of headers) for (const compressed of [false, true]) {
      const symbols = Buffer.concat([header, shared.value.data]);
      const data = compressed ? deflateSync(symbols) : symbols;
      const original = Buffer.from(data);
      const entries = { Length: data.length };
      if (compressed) entries.Filter = { kind:'name', value:'FlateDecode' };
      const value = { ...shared.value, data, dict:{kind:'dict', entries} };
      const table = new Map(objects).set('10 0', { ...shared, value });
      const context = createPdfImageEncodingContext(table);
      for (const pageHeader of headers) {
        const stream = { ...image, data: Buffer.concat([pageHeader, image.data]) };
        const label = key + ' globals=' + header.length + ' page=' + pageHeader.length + ' flate=' + compressed;
        assert.ok(context.decodeStream(stream).equals(expected), label);
        const {Filter, DecodeParms} = stream.dict.entries;
        const layered = { ...stream, data:deflateSync(stream.data), dict:{kind:'dict', entries:{
          ...stream.dict.entries, Filter:[{kind:'name', value:'FlateDecode'}, Filter], DecodeParms:[null, DecodeParms],
        }} };
        assert.ok(decodePdfEmbeddedStreamData(table,layered).equals(expected), label);
        assert.ok(context.decodeStream(layered,{withoutLastFilter:true}).equals(stream.data), label);
      }
      assert.deepEqual(data, original);
    }
  }
});

test('PDF-V003 registers valid and damaged inputs for every standard stream filter and the Brotli extension',async()=>{
  const damagedModel = parsePdfDocumentModel(sample(damagedText));
  for (const [index,[name,healthy,objectNumber,error]] of registry.entries()) {
    const good = parsePdfDocumentModel(sample(healthy)).objects.get(objectNumber+' 0').value;
    assert.ok(decodePdfStreamDataWithDiagnostics(good.data,good.dict).appliedFilters.includes(name), name);
    const bad = damagedModel.objects.get((index+6)+' 0').value;
    assert.equal(bad.dict.entries.Filter.value,name);
    assert.throws(()=>decodePdfStreamDataWithDiagnostics(bad.data,bad.dict),error,name);
  }
  const healthy = parsePdfDocumentModel(sample(fixture));
  const broken = parsePdfDocumentModel(sample(damaged));
  const reader = source(damaged,broken);
  for (const [index,item] of imageCodecs.entries()) {
    const stream = healthy.objects.get(item.key).value;
    const dict = index===3 ? {...stream.dict,entries:{...stream.dict.entries,DecodeParms:{
      kind:'dict',entries:{JBIG2Globals:healthy.objects.get('10 0').value},
    }}} : stream.dict;
    assert.ok(decodePdfStreamDataWithDiagnostics(stream.data,dict).appliedFilters.includes(item.name));
    await assert.rejects(reader.readImageResourceBuffer('pdf-image:'+item.key.replace(' ',':')+':1:I'+index),item.damaged);
  }
  const protectedBytes = sample(encrypted);
  const access = {password:'synthetic-owner-34',environmentBonds};
  const clear = parsePdfDocumentModel(protectedBytes,access);
  assert.match((await inspect(encrypted,clear)).pages[1].text,/AESV3 EXPLICIT STDCF 34/u);
  const locked = parsePdfDocumentModel(protectedBytes);
  const explicit = locked.getPages()[1].contents[0];
  const entries = [...locked.objects.values()].map(object=>({
    ref:{kind:'ref',objectNumber:object.objectNumber,generationNumber:object.generationNumber},
    value:object.value===explicit ? {...object.value,data:object.value.data.subarray(0,-1)} : object.value,
  }));
  const {Root,Info,Encrypt,ID}=locked.trailer.entries;
  const damagedCrypt = writePdfWithFullCrossReference(entries,{Root,Info,Encrypt,ID});
  files.writeFileSync(join(output,'pdf-damaged-crypt.pdf'),damagedCrypt);
  assert.throws(()=>parsePdfDocumentModel(damagedCrypt,access),/wrong final block length|bad decrypt|Invalid AESV3 encrypted PDF object/u);
});
