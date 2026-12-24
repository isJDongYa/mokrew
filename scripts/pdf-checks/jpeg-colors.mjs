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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { inflateSync } from 'node:zlib';
import { packageFile } from '../document-check.mjs';
import { compareFileEdit } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { paintPage } from './support/raster.mjs';
import { cmykCharts, rgbCharts } from './support/jpeg-charts.mjs';
import { engine, save, sha } from './support/runtime.mjs';

const { decodePdfDctData } = await engine('codec/pdfDct');
const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
// Build the independent reference using cc support/jpeg-reference.c -ljpeg -o /tmp/jpeg-reference.
const libjpeg = process.env.MOKREW_TEST_JPEG_WITNESS;
assert.ok(libjpeg, 'Set MOKREW_TEST_JPEG_WITNESS to the compiled jpeg-reference.c test program.');

function target(page, name) {
  const image = page.images.find(item => item.name === name);
  assert.ok(image?.editTarget, name);
  return { pageNumber: 1, imageName: name, target: image.editTarget };
}

const completed = new Set();

async function roundTrip({ source: path, bytes: input, manifest, label: variant }, edit) {
  const file = manifest.filename;
  const label = variant + '-' + file.slice(0, -4);
  assert.ok(!completed.has(label), 'duplicate JPEG case ' + label);
  const expected = new Map((manifest.records ?? manifest.swatches).map(item => [item.id, item]));
  if (manifest.records) for (const item of manifest.records) expected.set(item.id + 'Control', null);
  const seen = new Map();
  async function inspectImage(resource, readOriginal) {
    const id = resource.source.name;
    assert.ok(expected.has(id), id);
    assert.equal(resource.mimeType, 'image/png');
    seen.set(id, (seen.get(id) ?? 0) + 1);
    const item = expected.get(id);
    if (!item) return;
    const original = await readOriginal();
    assert.equal(original.mimeType, 'image/jpeg');
    assert.equal(sha(original.buffer), item.jpegSha256);
    if (item.storedBytes !== undefined) assert.equal(original.storedBytes, item.storedBytes);
    assert.equal(original.buffer.indexOf('Adobe'), item.adobe === undefined ? -1 : 6);
    if (item.adobe !== undefined) assert.equal(original.buffer[17], item.adobe);
  }
  const { before, after, output: saved } = await compareFileEdit({ file, path, input, label, edit, inspectImage });
  for (const name of expected.keys()) assert.equal(seen.get(name), 2, name + ' is decoded before and after the edit');
  for (const name of [path, saved]) execFileSync(qpdf, ['--check', name], { timeout: 30000 });
  completed.add(label);
  return { label, before, after };
}

function rgbStreams(model,record) {
  assert.equal(model.header.version,record.version);
  assert.equal(model.getPages().length,1);
  const resources=model.getPages()[0].resources.entries;
  const xObjects=model.resolve(resources.XObject).entries;
  const stored=[];
  for (const swatch of record.swatches) {
    const stream=model.resolve(xObjects[swatch.id]);
    const {Filter:filter,DecodeParms:params,ColorSpace:space}=stream.dict.entries;
    assert.equal(space.value,'DeviceRGB');
    if (swatch.chained) {
      assert.deepEqual(filter.map(item=>item.value),['FlateDecode','DCTDecode']);
      assert.equal(params[0],null);
      assert.equal(model.resolve(params[1]).entries.ColorTransform,swatch.parameter);
    } else {
      assert.equal(filter.value,'DCTDecode');
      assert.equal(model.resolve(params)?.entries.ColorTransform,swatch.parameter);
    }
    const hash=sha(stream.data);
    assert.equal(hash,swatch.streamSha256);
    stored.push({id:swatch.id,stream:hash});
  }
  return stored;
}

const byte=value=>Math.max(0,Math.min(255,Math.round(value)));
function yCbCr([y,cb,cr]) {
  return [y+1.402*(cr-128),y-.344136*(cb-128)-.714136*(cr-128),y+1.772*(cb-128)].map(byte);
}
function assertRgb(actual,expected,description) {
  assert.ok(actual.every((value,index)=>Math.abs(value-expected[index])<=3),
    JSON.stringify({description,actual,expected}));
}
function rgbPixels(canvas,record,updated,expectedRenderer) {
  const context=canvas.getContext('2d');
  const pixel=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data].slice(0,3);
  const probes=[[24,64],[64,64],[24,24],[64,24]];
  const {version,background,swatches,samples}=record;
  return swatches.map(swatch=>{
    const changed=updated&&swatch.id==='Raw';
    const shift=changed&&version==='1.0'?8:0;
    const opacity=changed&&version==='2.0'?.5:1;
    const values=probes.map(([x,y],index)=>{
      const rgb=swatch.expected?yCbCr(samples[index]):samples[index];
      const expected=rgb.map((value,channel)=>byte(opacity*value+(1-opacity)*background[channel]));
      const actual=pixel(swatch.x+x+shift,swatch.y+y);
      assertRgb(actual,expected,[version,expectedRenderer,swatch.id,index,updated]);
      return actual;
    });
    if (version==='1.0'&&swatch.id==='Raw') {
      assertRgb(pixel(swatch.x+6,swatch.y+65),changed?background:samples[0],
        [version,expectedRenderer,'Left edge',updated]);
    }
    return {id:swatch.id,values};
  });
}

function inspectRgb({ model, native, reference, rendered, page }, record, updated) {
  const images = rgbStreams(model, record);
  const nativePixels = rgbPixels(native, record, updated, 'native');
  const referencePixels = rgbPixels(reference, record, updated, 'Poppler');
  for (const swatch of nativePixels) {
    const expected = referencePixels.find(item => item.id === swatch.id);
    swatch.values.forEach((pixel, index) => assertRgb(pixel, expected.values[index], [swatch.id, index, 'Poppler']));
  }
  target(page, 'Raw');
  return { rendered, images, nativePixels, referencePixels };
}

for (const version of ['1.0', '2.0']) {
  for (const chart of rgbCharts(version)) {
    const { manifest } = chart;
    const first = manifest.swatches[0];
    const edit = version === '1.0'
      ? { kind: 'pdf.setImagePlacement', x: first.x + 12, y: first.y + 4, width: 80, height: 80 }
      : { kind: 'pdf.setImageOpacity', opacity: .5 };
    const loaded = await roundTrip(chart, (doc, { page }) => checkedEdit(doc, { ...edit, ...target(page, 'Raw') }));
    const before = inspectRgb(loaded.before, manifest, false);
    const after = inspectRgb(loaded.after, manifest, true);
    assert.deepEqual(before.images, after.images);
    for (const renderer of Object.keys(before.rendered)) assert.notEqual(before.rendered[renderer], after.rendered[renderer]);
    save(loaded.label, { version, edit, before, after });
  }
}

function cmykStreams(model,manifest,updated) {
  assert.equal(model.header.version,manifest.version);
  assert.equal(model.getPages().length,1);
  const resources=model.getPages()[0].resources.entries;
  const xObjects=model.resolve(resources.XObject).entries;
  if (updated) {
    const states=model.resolve(resources.ExtGState).entries;
    assert.equal(model.resolve(states.MokrewImageAlpha500000).entries.ca,.5);
  }
  return manifest.records.map(item=>{
    const {id,parameter,cmyk,adobe}=item;
    const jpeg=model.resolve(xObjects[id]),control=model.resolve(xObjects[id+'Control']);
    assert.equal(jpeg.dict.entries.ColorSpace.value,'DeviceCMYK');
    assert.equal(control.dict.entries.ColorSpace.value,'DeviceCMYK');
    assert.equal(jpeg.dict.entries.Filter.value,'DCTDecode');
    assert.equal(control.dict.entries.Filter.value,'FlateDecode');
    assert.equal(model.resolve(jpeg.dict.entries.DecodeParms)?.entries.ColorTransform,parameter);
    assert.equal(sha(jpeg.data),item.jpegSha256);
    assert.equal(jpeg.data.indexOf('Adobe'),adobe===undefined?-1:6);
    if (adobe!==undefined) assert.equal(jpeg.data[17],adobe);
    const provided=inflateSync(control.data);
    const independent=execFileSync(libjpeg,['decode',adobe===undefined?(cmyk?'0':'1'):'-1'],{input:jpeg.data});
    assert.deepEqual(independent,provided);
    assert.equal(sha(independent),item.rawSha256);
    assert.deepEqual(decodePdfDctData(jpeg.data,32*32*4,parameter),independent,id);
    if (id==='Ycck'||id==='Raw') {
      assert.notDeepEqual(decodePdfDctData(jpeg.data,32*32*4,1-parameter),independent,id+' opposite transform');
    }
    return {id,decodedCmyk:sha(independent),originalJpeg:sha(jpeg.data)};
  });
}

function cmykPixels(canvas,manifest) {
  const context=canvas.getContext('2d');
  const pixel=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data].slice(0,3);
  return manifest.records.map(({id,x,jpegY,controlY})=>{
    const colors=[[20,48],[60,48],[20,16],[60,16]].map(([dx,dy])=>{
      const jpeg=pixel(x+dx,jpegY+dy),control=pixel(x+dx,controlY+dy);
      assert.deepEqual(jpeg,control,id);
      return jpeg;
    });
    assert.equal(new Set(colors.map(color=>color.join(','))).size,4);
    return {id,colors};
  });
}

function checkCmykEdit(before,after,manifest) {
  const distance=(color,background)=>color.reduce((sum,value,index)=>sum+Math.abs(value-background[index]),0);
  assert.deepEqual(after.streams,before.streams);
  for (const renderer of Object.keys(before.renders)) {
    assert.notEqual(after.renders[renderer],before.renders[renderer]);
    for (const [index,swatch] of before.pixels[renderer].entries()) {
      const changed=after.pixels[renderer][index];
      if (swatch.id==='Ycck') {
        swatch.colors.forEach((oldColor,index)=>{
          assert.ok(distance(changed.colors[index],manifest.background)<.75*distance(oldColor,manifest.background));
        });
      } else assert.deepEqual(changed,swatch);
    }
  }
}

function inspectCmyk({ model, native, reference, rendered, page }, manifest, updated) {
  const streams = cmykStreams(model, manifest, updated);
  for (const name of ['Ycck', 'YcckControl']) target(page, name);
  return { streams, renders: rendered, pixels: {
    native: cmykPixels(native, manifest), reference: cmykPixels(reference, manifest),
  } };
}

for (const chart of cmykCharts(libjpeg)) {
  const command = (page, name) => ({ kind: 'pdf.setImageOpacity', ...target(page, name), opacity: .5 });
  const loaded = await roundTrip(chart, async (doc, { page }) => {
    const stale = command(page, 'YcckControl');
    const first = checkedEdit(doc, command(page, 'Ycck'));
    assert.throws(() => doc.apply(stale), { code: 'PDF_AST_REVISION_CONFLICT' });
    assert.equal(doc.ast(), first);
    const current = await paintPage(chart.source, first, 1, 1);
    checkedEdit(doc, command(current.page, 'YcckControl'));
  });
  const before = inspectCmyk(loaded.before, chart.manifest, false);
  const after = inspectCmyk(loaded.after, chart.manifest, true);
  checkCmykEdit(before, after, chart.manifest);
  save(loaded.label, { edit: 'pdf.setImageOpacity', before, after });
}
assert.equal(completed.size, 6);
console.log('Verified RGB, YCbCr, CMYK and YCCK transforms and placement or opacity after undo, redo and reopen.');
