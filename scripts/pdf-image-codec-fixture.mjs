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
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const imageFixture = 'pdf-42-native-image-filters-and-stencils.pdf';
export const width = 528;
export const height = 310;
const white = [255,255,255];
const blue = [38,79,140];
const rust = [193,66,33];
const chartreuse = [62,152,77];
const paper = '1 1 1 rg 0 0 528 310 re f\n';
const fmt = value => Buffer.isBuffer(value) ? value : Buffer.from(value,'latin1');
const stream = (dictionary, bytes) => {
  const payload = fmt(bytes);
  return Buffer.concat([fmt(`<< ${dictionary} /Length ${payload.length} >>\nstream\n`),payload,fmt('\nendstream')]);
};
function packagePdf(objects) {
  const buffers = [fmt('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const offsets = [];
  let length = buffers[0].length;
  for (const [index,body] of objects.entries()) {
    offsets.push(length);
    const data = Buffer.concat([fmt(`${index+1} 0 obj\n`),fmt(body),fmt('\nendobj\n')]);
    buffers.push(data);
    length += data.length;
  }
  const xref = ['0000000000 65535 f ',...offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n ')];
  buffers.push(fmt(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(buffers);
}
const rgb = color => color.map(channel=>channel/255).join(' ');
const label = title => `q 0 0 0 rg BT /F0 8 Tf 8 100 Td (${title}) Tj ET Q\n`;
const place = (name,x=8,y=7,w=112,h=82) => `q ${w} 0 0 ${h} ${x} ${y} cm /${name} Do Q`;
const fill = (color,x=8,y=7,w=112,h=82)=>`${rgb(color)} rg ${x} ${y} ${w} ${h} re f`;
function inlineMask() {
  return Buffer.concat([
    fmt(`q ${rgb(chartreuse)} rg 51 0 0 82 69 7 cm BI /W 5 /H 3 /IM true /D [1 0] ID\n`),
    Buffer.from([0x50,0xa8,0x30]),fmt('\nEI Q'),
  ]);
}
const panels = [
  ['DCT JPEG',place('Jpeg'),[[27,47,[29,78,145]],[70,44,[242,212,90]],[104,35,[182,48,49]]]],
  ['JPX with ASCIIHex prefix',place('Jpeg2000'),[[27,47,[29,78,145]],[70,44,[242,212,91]],[104,35,[182,48,49]]]],
  ['Group 4 fax',place('Fax'),[[25,39,white],[61,62,[0,0,0]],[96,30,white],[96,61,[0,0,0]]]],
  ['JBIG2 with indirect globals',place('BiLevel'),[[27,22,white],[80,60,white],[102,46,[0,0,0]]]],
  ['Inverse Decode array',place('Decode'),[
    [19,69,white],[43,69,[191,191,191]],[75,69,[127,127,127]],[107,69,[0,0,0]],
    [19,28,[0,0,0]],[107,28,white],
  ]],
  ['Colour key and soft mask',fill(blue)+' '+place('Key',8,7,52,82)+' '+place('Soft',68,7,52,82),[
    [20,69,blue],[50,69,chartreuse],[20,28,chartreuse],[50,28,blue],
    [80,69,blue],[107,69,[116,72,86]],[80,28,rust],[107,28,blue],
  ]],
  ['Explicit one-bit mask',fill(blue)+' '+place('Explicit'),[
    [23,69,rust],[51,69,blue],[80,69,blue],[108,69,rust],
    [23,27,blue],[51,27,rust],[80,27,blue],[108,27,blue],
  ]],
  ['Standalone stencil and inline stencil',Buffer.concat([fmt(fill(blue)+' '+rgb(rust)+' rg '+place('Stencil',8,7,51,82)+' '),inlineMask()]),[
    [12,76,rust],[23,76,blue],[33,76,rust],[43,76,blue],[54,76,rust],
    [12,48,blue],[23,48,rust],[33,48,blue],[43,48,rust],[54,48,blue],
    [13,20,rust],[53,20,rust],[74,76,blue],[84,76,chartreuse],[95,76,blue],[106,76,chartreuse],
    [74,49,chartreuse],[84,49,blue],[95,49,chartreuse],[106,49,blue],[114,49,chartreuse],
  ]],
];
function coordinates(slot) {
  return [slot%4*132, slot<4 ? 164 : 33];
}
function commands() {
  return Buffer.concat([fmt(paper),...panels.flatMap(([name,body],index)=>{
    const [x,y]=coordinates(index);
    return [fmt(`q 1 0 0 1 ${x} ${y} cm\n${label(name)}`),fmt(body),fmt('\nQ\n')];
  })]);
}
export const imageProbes = panels.flatMap(([name,,probes],index)=>{
  const [x,y]=coordinates(index);
  return probes.map(([dx,dy,color])=>({name,x:x+dx,y:height-y-dy,color,tolerance:12}));
});
export function assertImagePixels(getPixel,name) {
  const differences = [];
  for (const point of imageProbes) {
    const actual=getPixel(point.x,point.y);
    if (actual[3]!==255 || point.color.some((value,index)=>Math.abs(value-actual[index])>point.tolerance)) {
      differences.push({...point,actual});
    }
  }
  assert.deepEqual(differences,[],name);
}
const ximage = '/Type /XObject /Subtype /Image';
const rgbImage = '/ColorSpace /DeviceRGB /BitsPerComponent 8';
const grayImage = '/ColorSpace /DeviceGray';
const red = [255,0,0];
const opaqueInk = Buffer.from([...rust,...rust,...rust,...rust,...rust,...rust,...rust,...rust]);
export function buildImageFixture(codecs) {
  const resources = '/Resources << /Font << /F0 5 0 R >> /XObject << /Jpeg 6 0 R /Jpeg2000 7 0 R /Fax 8 0 R '
    +'/BiLevel 9 0 R /Decode 11 0 R /Key 15 0 R /Soft 16 0 R /Explicit 18 0 R /Stencil 20 0 R >> >>';
  return packagePdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${resources} /Contents 4 0 R >>`,
    stream('',commands()),'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    stream(`${ximage} /Width 64 /Height 40 ${rgbImage} /Interpolate false /Filter /DCTDecode`,codecs.jpeg),
    stream(`${ximage} /Width 64 /Height 40 /Interpolate true /Filter [/ASCIIHexDecode /JPXDecode] /DecodeParms [null null]`,codecs.jpxWrapped),
    stream(`${ximage} /Width 64 /Height 40 ${grayImage} /BitsPerComponent 1 /Filter /CCITTFaxDecode /DecodeParms << /K -1 /Columns 64 /Rows 40 /BlackIs1 false >>`,codecs.fax),
    stream(`${ximage} /Width 399 /Height 400 ${grayImage} /BitsPerComponent 1 /Filter /JBIG2Decode /DecodeParms 14 0 R`,codecs.jbig2),
    stream('/Filter /FlateDecode',codecs.globalsDeflated),
    stream(`${ximage} /Width 13 0 R /Height 2 ${grayImage} /BitsPerComponent 8 /Decode 12 0 R /Interpolate false /Intent /AbsoluteColorimetric`,Buffer.from([0,64,128,255,255,128,64,0])),
    '[1 0]','4','<< /JBIG2Globals 10 0 R >>',
    stream(`${ximage} /Width 2 /Height 2 ${rgbImage} /Mask 21 0 R`,Buffer.from([...red,...chartreuse,...chartreuse,...red])),
    stream(`${ximage} /Width 2 /Height 2 ${rgbImage} /SMask 17 0 R`,opaqueInk.subarray(0,12)),
    stream(`${ximage} /Width 2 /Height 2 ${grayImage} /BitsPerComponent 8`,Buffer.from([0,128,255,0])),
    stream(`${ximage} /Width 4 /Height 2 ${rgbImage} /Mask 19 0 R`,opaqueInk),
    stream(`${ximage} /Width 4 /Height 2 /ImageMask true /BitsPerComponent 1 /Decode [1 0]`,Buffer.from([0x90,0x40])),
    stream(`${ximage} /Width 5 /Height 3 /ImageMask true /BitsPerComponent 1`,Buffer.from([0x50,0xa8,0x30])),
    '[255 255 0 0 0 0]',
  ]);
}
if (resolve(process.argv[1]??'')===fileURLToPath(import.meta.url)) {
  const dir=resolve(process.argv[2]);
  const from = n=>readFileSync(join(dir,'codec-'+n+'-0.bin'));
  const { deflateSync } = await import('node:zlib');
  const payloads={ jpeg:from(6), jpxWrapped:fmt(from(7).toString('hex')+'>'), fax:from(8),
    jbig2:from(9),globalsDeflated:deflateSync(from(10)) };
  writeFileSync(join(resolve(process.argv[3]),imageFixture),buildImageFixture(payloads));
}
