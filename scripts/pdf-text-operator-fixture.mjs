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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const textFixture = 'pdf-40-native-text-clipping-and-type3-atlas.pdf';
export const width = 520;
export const height = 340;
const [red,blue] = ['0.75 0.16 0.18','0.16 0.32 0.72'];
const white = [255,255,255];
const navy = [41,82,184];
const rust = [191,41,46];
const charcoal = [0,0,0];
const paper = `1 1 1 rg 0 0 ${width} ${height} re f\n0 g\n`;
const label = (x,y,text) => `q 0 g BT /Caption 8 Tf 1 0 0 1 ${x} ${y} Tm (${text}) Tj ET Q\n`;
const literal = value => Buffer.isBuffer(value) ? value : Buffer.from(value,'latin1');
const stream = (dictionary, bytes) => {
  const payload = literal(bytes);
  return Buffer.concat([literal(`<< ${dictionary} /Length ${payload.length} >>\nstream\n`),payload,literal('\nendstream')]);
};
function packagePdf(objects) {
  const buffers = [literal('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const offsets = [];
  let length = buffers[0].length;
  for (const [index,body] of objects.entries()) {
    offsets.push(length);
    const data = Buffer.concat([literal(`${index+1} 0 obj\n`),literal(body),literal('\nendobj\n')]);
    buffers.push(data);
    length += data.length;
  }
  const xref = ['0000000000 65535 f ',...offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n ')];
  buffers.push(literal(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(buffers);
}
const wrap = (x,y,body)=>`q 1 0 0 1 ${x} ${y} cm\n${body}\nQ\n`;
const token = (str,x=16,y=17,after='')=>`1 0 0 1 ${x} ${y} Tm (${str}) Tj ${after}`;
const modeProbes = [0,1,2,3,4,5,6,7].map(mode => {
  const painted = mode===0 || mode===2;
  const clipped = mode >= 4;
  const stroked = [1,2,5,6].includes(mode);
  const x = mode % 4 * 130, y = mode < 4 ? 219 : 98;
  return {
    name:'Tr ' + mode,
    x,y,
    body:`0 g ${red} RG 6 w BT /Font 44 Tf ${mode} Tr ${token('A')} ${token('B',70)} ET` +
      (clipped ? ` ${blue} rg 4 4 121 78 re f` : ''),
    probes:[
      [26,26,clipped ? navy : painted ? charcoal : white],
      [46,30,white],
      [83,27,clipped ? navy : painted ? charcoal : white],
      [18,30,stroked ? rust : white],
      [31,33,stroked ? rust : white],
    ],
  };
});
const text = body=>`0 g BT /Font 40 Tf 0 Tr ${body} ET`;
const positionProbes = [
  {
    name:'Type 3 d0 d1',x:0,y:217,
    body:`${blue} rg BT /Stencil 48 Tf 3 Tr ${token('A',16,16)} ${token('B',77,16)} 0 Tr ${token('AB',7,48)} ET`,
    probes:[[27,30,rust,true],[90,30,navy,true],[72,55,white],[108,30,white],[19,63,rust],[49,63,navy]],
  },
  {
    name:'Tc and Tw',x:135,y:217,
    body:text(token('A B',12,20).replace('(A B) Tj','7 Tc 6 Tw (A B) Tj')),
    probes:[[21,28,charcoal],[76,28,charcoal],[57,28,white]],
  },
  {
    name:'Tz Tf Ts',x:265,y:217,
    body:text('50 Tz 13 Ts 1 0 0 1 14 15 Tm (AB) Tj'),
    probes:[[21,35,charcoal],[31,35,charcoal],[21,21,white],[28,36,white]],
  },
  {
    name:'TD Td TL T*',x:390,y:217,
    body:text('1 0 0 1 12 83 Tm 0 -18 TD (A) Tj 29 0 Td (A) Tj T* (B) Tj 18 TL T* (A) Tj'),
    probes:[[19,75,charcoal],[48,75,charcoal],[49,52,charcoal],[48,37,charcoal],[20,44,white]],
  },
  {
    name:'Tm Tj TJ',x:0,y:86,
    body:text('1 0 0 1 15 49 Tm [(A) -450 (B)] TJ 1 0 0 1 15 11 Tm (AB) Tj'),
    probes:[[25,55,charcoal],[66,60,charcoal],[50,60,white],[46,25,charcoal]],
  },
  {
    name:"Quote operators",x:136,y:86,
    body:text(`1 0 0 1 14 76 Tm 19 TL (A) ' 8 6 (A B) "`),
    probes:[[21,65,charcoal],[22,43,charcoal],[78,45,charcoal],[82,67,white]],
  },
  {
    name:'BT clears matrices and ET persists text properties',x:255,y:86,
    body:`q 1 0 0 1 9 20 cm 0 g BT /Font 40 Tf 2 Tc 1 0 0 1 41 29 Tm (A) Tj ET BT (B) Tj ET Q`,
    probes:[[19,27,charcoal],[58,56,charcoal],[37,27,white]],
  },
  {
    name:'PDF 2 q Q restore both text matrices',x:387,y:86,
    body:text('19 TL 1 0 0 1 12 52 Tm q 1 0 0 1 67 56 Tm (A) Tj Q (B) Tj T* (A) Tj'),
    probes:[[21,61,charcoal],[21,42,charcoal],[77,61,charcoal],[53,61,white]].map(([x,y,value])=>[x,y,value,true]),
  },
];
export const textProbes = [modeProbes,positionProbes].map(cases=>cases.flatMap(({name,x,y,probes})=>
  probes.map(([dx,dy,value,echoOnly])=>({name,x:x+dx,y:height-y-dy,value,echoOnly}))));
export function assertTextAtlasPixels(sample,page,name,echo=true) {
  const failures=[];
  for(const probe of textProbes[page]) {
    if (probe.echoOnly && !echo) continue;
    const actual=sample(probe.x,probe.y);
    if (actual[3]!==255 || probe.value.some((expected,i)=>Math.abs(expected-actual[i])>15)) failures.push({...probe,actual});
  }
  assert.deepEqual(failures,[],name);
}
export function buildTextFixture(font) {
  const nativeGraphics = cases => paper + cases.map(({name,x,y,body})=>wrap(x,y,label(3,88,name)+body)).join('');
  const res = '/Resources << /Font << /Font 7 0 R /Stencil 10 0 R /Caption 13 0 R >> >>';
  return packagePdf([
    '<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${res} /Contents 5 0 R >>`,
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${res} /Contents 6 0 R >>`,
    stream('',nativeGraphics(modeProbes)),stream('',nativeGraphics(positionProbes)),
    '<< /Type /Font /Subtype /TrueType /BaseFont /EchoAtlasFixture-Regular /FirstChar 32 /LastChar 66 /Widths [300 ' + '300 '.repeat(32) + '600 600] /Encoding /WinAnsiEncoding /FontDescriptor 8 0 R >>',
    '<< /Type /FontDescriptor /FontName /EchoAtlasFixture-Regular /Flags 32 /FontBBox [0 -200 600 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /StemV 60 /FontFile2 9 0 R >>',
    stream('/Length1 ' + font.length,font),
    '<< /Type /Font /Subtype /Type3 /Name /FixtureType3 /FontBBox [70 80 590 665] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 11 0 R /B 12 0 R >> /Encoding << /Type /Encoding /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [600 640] /Resources << >> >>',
    stream('',`600 0 d0 ${red} rg 100 100 450 500 re f`),
    stream('','640 0 102 100 535 610 d1 102 100 433 510 re f'),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ]);
}
if (resolve(process.argv[1]??'')===fileURLToPath(import.meta.url)) {
  const target=join(resolve(process.argv[3]),textFixture);
  mkdirSync(dirname(target),{recursive:true});
  writeFileSync(target,buildTextFixture(readFileSync(process.argv[2])));
}
