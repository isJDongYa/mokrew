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

export const colorFixture = 'pdf-41-calibrated-color-and-shading-atlas.pdf';
export const width = 528;
export const height = 329;
const white = [255,255,255];
const grey = value => [value,value,value];
const darkCyan = [46,148,184];
const red = [204,51,26];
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
const label = title => `q 0 0 0 rg BT /F0 8 Tf 6 86 Td (${title}) Tj ET Q\n`;
const paint = color => `${color} 6 6 114 72 re f`;
const tile = '/Type /Pattern /PatternType 1 /TilingType 1 /BBox [0 0 12 12] /XStep 12 /YStep 12 /Resources << >>';
const devicePattern = '/TintPattern cs 0.18 0.58 0.72 /Stencil scn 6 6 114 72 re f';
const whitePoint = '[0.95047 1 1.08883]';
const colorMatrix = '[.4124564 .2126729 .0193339 .3575761 .7151522 .1191920 .1804375 .0721750 .9503041]';
const colors = [
  ['CalGray gamma',paint('/Grey cs .5 sc'),[[30,30,grey(137),15]]],
  ['CalRGB white and matrix',paint('/Cal cs .5 .5 .5 sc'),[[30,30,grey(137),15]]],
  ['CIELAB range and white',paint('/LabA cs 50 0 0 sc'),[[30,30,grey(119),11]]],
  ['ICC profile and alternate',paint('/Profile cs 0.1 .55 .8 sc'),[[30,30,[26,140,204],12]]],
  ['Indexed lookup stream',paint('/Palette cs 2 sc'),[[30,30,[26,179,97],8]]],
  ['Separation tint',paint('/Harbor cs .5 scn'),[[30,30,[128,64,191],8]]],
  ['DeviceN tint',paint('/InkMix cs .75 .25 scn'),[[30,30,[64,191,64],8]]],
  ['DefaultGray mapping',paint('.5 g'),[[30,30,grey(188),15]]],
  ['Uncolored pattern',devicePattern,[[27,38,darkCyan,15],[32,38,white,10]]],
  ['Rendering intents',paint('/Perceptual ri .2 .45 .75 rg')+' /Proof gs',[[30,30,[51,115,191],10]]],
  ['Graphics state and process inks','/Plate gs 0.8 0.2 0.1 rg 6 6 114 72 re f /LegacyPlate gs',[[30,30,red,10,true]]],
  ['Device operator selects space',paint('/Palette cs 2 sc .8 .2 .1 rg .1 .5 .3 sc'),[[30,30,[26,128,77],10]]],
];
const shadings = [
  ['Radial gradient','/Radial sh',[[68,46,grey(16),10],[95,46,grey(96),12],[115,46,white,8]]],
  ['Type 1 matrix and domain','/TwoInput sh',[[41,29,[58,72,64],13],[80,59,[172,191,64],14],[22,36,white,8]]],
  ['Sampled Function Type 0','/Sampled sh',[[8,39,[26,51,77],10],[63,39,[179,102,26],15],[114,39,[51,153,128],18]]],
  ['Exponential function Type 2','/Power sh',[[12,39,grey(26),7],[63,39,grey(64),10],[112,39,grey(128),10],[4,39,white,6]]],
  ['Stitched function Type 3','/Stitched sh',[[28,39,[42,0,0],20],[61,39,[122,0,0],16],[68,39,[0,113,0],16],[96,39,[0,57,0],18]]],
  ['Conditional Type 4','/Calculator sh',[[34,39,grey(16),10],[89,39,grey(63),10]]],
  ['Free-form Gouraud','/Mesh4 sh',[[36,23,[155,57,43],32],[107,67,white,10]]],
  ['Lattice Gouraud','/Mesh5 sh',[[37,25,[136,79,40],34],[81,59,[56,150,88],12]]],
  ['Coons patch','/Mesh6 sh',[[33,21,[146,70,53],32],[83,57,[69,150,80],12]]],
  ['Tensor patch','/Mesh7 sh',[[33,21,[146,70,53],32],[83,57,[69,150,80],12]]],
  ['Multifunction channel array','/Channel sh',[[33,33,[55,200,0],10],[93,33,[196,59,0],10]]],
  ['Painted pattern and axial','/Pattern cs /Painted scn 6 6 114 72 re f /WideAxis sh',[[39,50,red,10],[57,50,white,10],[79,50,[76,51,179],19]]],
];
export const colorProbes = [colors,shadings].map((cases,index)=>cases.flatMap(([name,,probes],slot)=> {
  const x = slot % 4 * 132;
  const y = height-(Math.floor(slot/4) * 109 + 114);
  return probes.map(([dx,dy,value,tolerance,echoOnly])=>({name,page:index+1,x:x+dx,y:height-y-dy,value,tolerance,echoOnly}));
}));
export function assertColorPixels(sample,page,name,echo=true) {
  const failures=[];
  for(const probe of colorProbes[page-1]) {
    if (probe.echoOnly && !echo) continue;
    const actual=sample(probe.x,probe.y);
    if (actual[3]!==255 || probe.value.some((expected,i)=>Math.abs(expected-actual[i])>probe.tolerance)) failures.push({...probe,actual});
  }
  assert.deepEqual(failures,[],name);
}
function commands(cases) {
  return '1 1 1 rg 0 0 528 329 re f\n' + cases.map(([name,body],index)=>{
    const x = (index%4)*132;
    const y = height-(Math.floor(index/4)*109 + 114);
    return `q 1 0 0 1 ${x} ${y} cm\n${label(name)}q 0 3 125 79 re W n\n${body}\nQ Q\n`;
  }).join('');
}
const mesh = type => `/ShadingType ${type} /ColorSpace /DeviceRGB /BitsPerCoordinate 8 /BitsPerComponent 8 /Decode [8 117 9 74 0 1 0 1 0 1]`;
const matrixGrid = [[0,0],[85,0],[170,0],[255,0],[255,85],[255,170],[255,255],
  [170,255],[85,255],[0,255],[0,170],[0,85]];
const [cr,cg,cb,cy] = [[230,30,30],[30,100,40],[50,210,70],[83,100,150]];

export function buildColorFixture(profile) {
  const resources1 = '/Resources << /Font << /F0 7 0 R >> /ColorSpace << /Grey [/CalGray << /WhitePoint '+whitePoint+' /BlackPoint [0 0 0] /Gamma 2 >>] '
    + '/Cal [/CalRGB << /WhitePoint '+whitePoint+' /Gamma [2 2 2] /Matrix '+colorMatrix+' >>] '
    + '/LabA [/Lab << /WhitePoint [.9642 1 .8249] /BlackPoint [0 0 0] /Range [-24 24 -30 30] >>] '
    + '/Profile [/ICCBased 8 0 R] /Palette [/Indexed /DeviceRGB 3 9 0 R] /Harbor [/Separation /HarborGreen /DeviceRGB 10 0 R] '
    + '/InkMix [/DeviceN [/InkGreen /InkRuby] /DeviceRGB 11 0 R << /Subtype /DeviceN >>] '
    + '/DefaultGray [/CalGray << /WhitePoint '+whitePoint+' /Gamma 1 >>] /TintPattern [/Pattern /DeviceRGB] >> '
    + '/Pattern << /Stencil 12 0 R >> /ExtGState << /Proof << /RI /Saturation >> /Plate 13 0 R /LegacyPlate 14 0 R >> >>';
  const resources2 = '/Resources << /Font << /F0 7 0 R >> /Pattern << /Painted 15 0 R >> /Shading << '
    + '/Radial 16 0 R /TwoInput 17 0 R /Sampled 18 0 R /Power 19 0 R /Stitched 20 0 R /Calculator 21 0 R '
    + '/Mesh4 22 0 R /Mesh5 23 0 R /Mesh6 24 0 R /Mesh7 25 0 R /Channel 26 0 R /WideAxis 27 0 R >> >>';
  const attrs = [
    '<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${resources1} /Contents 5 0 R >>`,
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${resources2} /Contents 6 0 R >>`,
    stream('',commands(colors)),stream('',commands(shadings)),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    stream('/N 3 /Alternate /DeviceRGB /Range [0 1 0 1 0 1]',profile),
    stream('',Buffer.from([10,10,10,153,64,26,26,179,97,19,58,180])),
    '<< /FunctionType 2 /Domain [0 1] /C0 [1 .5 1] /C1 [0 0 .5] /N 1 >>',
    stream('/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]','{ 1 exch sub exch 1 exch sub exch .25 }'),
    stream(tile+' /PaintType 2','1 0 4 12 re f'),
    '<< /Type /ExtGState /OP true /op false /OPM 1 /HT 28 0 R /TR /Identity /TR2 29 0 R /BG2 30 0 R /UCR2 31 0 R >>',
    '<< /Type /ExtGState /OP false /OPM 0 /HT /Default /TR2 /Default /BG2 /Default /UCR2 /Default >>',
    stream('/Type /Pattern /PatternType 1 /TilingType 1 /BBox [0 0 24 12] /XStep 24 /YStep 12 /Resources << >> /PaintType 1',`${rgb(red)} rg 0 0 9 12 re f`),
    '<< /ShadingType 3 /ColorSpace /DeviceGray /Coords [64 46 .1 64 46 47] /Extend [false false] /Function << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [.57] /N 1 >> >>',
    '<< /ShadingType 1 /ColorSpace /DeviceRGB /Domain [-1 1 -2 2] /Matrix [46 0 0 16 65 43] /BBox [29 17 99 73] /Function 32 0 R >>',
    '<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [8 39 116 39] /Extend [true true] /Function 33 0 R >>',
    '<< /ShadingType 2 /ColorSpace /DeviceGray /Coords [8 39 116 39] /Domain [.2 .8] /Extend [false false] /Function 34 0 R >>',
    '<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [8 39 116 39] /Function 35 0 R >>',
    '<< /ShadingType 2 /ColorSpace /DeviceGray /Coords [8 39 116 39] /Extend [true true] /Function 36 0 R >>',
    stream(mesh(4)+' /BitsPerFlag 8',Buffer.from([0,0,0,...cr,0,255,0,...cg,0,0,255,...cb])),
    stream(mesh(5)+' /VerticesPerRow 2',Buffer.from([0,0,...cr,255,0,...cg,0,255,...cy,255,255,...cb])),
    stream(mesh(6)+' /BitsPerFlag 8',Buffer.from([0,...matrixGrid.flat(),...cr,...cg,...cb,...cy])),
    stream(mesh(7)+' /BitsPerFlag 8',Buffer.from([0,...matrixGrid.flat(),85,85,170,85,170,170,85,170,...cr,...cg,...cb,...cy])),
    '<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [8 39 116 39] /Function [37 0 R 38 0 R 39 0 R] >>',
    '<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [70 40 121 40] /Function << /FunctionType 2 /Domain [0 1] /N 1 /C0 [.3 .2 .7] /C1 [.3 .2 .7] >> >>',
    '<< /Type /Halftone /HalftoneType 1 /Frequency 64 /Angle 15 /SpotFunction /Round >>',
    '<< /FunctionType 2 /Domain [0 1] /Range [0 1] /N 1 >>',
    '<< /FunctionType 2 /Domain [0 1] /Range [0 .75] /N 2 >>',
    '<< /FunctionType 2 /Domain [0 1] /Range [-1 1] /C0 [-.5] /C1 [1] /N 1 >>',
    stream('/FunctionType 4 /Domain [-1 1 -2 2] /Range [0 1 0 1 0 1]','{ 2 add 4 div exch 1 add 2 div exch .25 }'),
    stream('/FunctionType 0 /Domain [0 1] /Range [.1 .7 .2 .6 .1 .5] /Size [3] /BitsPerSample 8 /Encode [0 2] /Decode [.1 .7 .2 .6 .1 .5]',Buffer.from([0,0,128,255,128,0,43,255,255])),
    '<< /FunctionType 2 /Domain [.2 .8] /Range [.1 .5] /N 2 >>',
    '<< /FunctionType 3 /Domain [0 1] /Range [0 1 0 1 0 1] /Functions [40 0 R 41 0 R] /Bounds [.5] /Encode [0 .5 .5 0] >>',
    stream('/FunctionType 4 /Domain [0 1] /Range [0 1]','{ dup .5 lt { dup mul } { 1 exch sub } ifelse }'),
    '<< /FunctionType 2 /Domain [0 1] /N 1 >>',
    '<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [1] /C1 [0] >>',
    '<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0] /C1 [0] >>',
    '<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 0 0] /C1 [1 0 0] >>',
    '<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 0 0] /C1 [0 1 0] >>',
  ];
  return packagePdf(attrs);
}
if (resolve(process.argv[1]??'')===fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[3]),colorFixture),buildColorFixture(readFileSync(process.argv[2])));
}
