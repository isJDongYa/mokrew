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
import { readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const iccFixture='pdf-58-native-icc-profile-and-rendering-intents.pdf';
export const width=545;
export const height=310;
const white=[255,255,255];
const perceptual=[191,150,50];
const relative=[255,0,75];
const saturation=[206,87,151];
const matrix=[199,116,54];
const alternate=[179,115,61];
const fmt=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
const stream=(dictionary,value)=>{
  const data=fmt(value);
  return Buffer.concat([fmt(`<< ${dictionary} /Length ${data.length} >>\nstream\n`),data,fmt('\nendstream')]);
};
function packagePdf(objects){
  const pieces=[fmt('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const offsets=[];
  let length=pieces[0].length;
  for(const [index,body] of objects.entries()){
    offsets.push(length);
    const object=Buffer.concat([fmt(`${index+1} 0 obj\n`),fmt(body),fmt('\nendobj\n')]);
    pieces.push(object);
    length+=object.length;
  }
  const xref=['0000000000 65535 f ',...offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n ')];
  pieces.push(fmt(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(pieces);
}
const area=(x,y)=>`${x} ${y} 119 75 re f`;
const color='.70 .45 .24';
const labels=[
  [10,278,'Perceptual A2B0'],[145,278,'Saturation A2B2'],[280,278,'Recovered by Q'],[415,278,'Relative colorimetric A2B1'],
  [10,150,'ExtGState Perceptual'],[145,150,'Matrix and TRC profile'],[280,150,'Image local saturation intent'],[415,150,'Shading local perceptual intent'],
  [10,37,'Missing profile fallback'],[145,37,'White paper control'],[280,37,'Set paint after the intent'],[415,37,'Absolute colorimetric'],
];
export const iccProbes=[
  [44,239,perceptual,false],[184,239,saturation,false],[320,239,perceptual,false],[450,239,relative],
  [44,103,perceptual,false],[184,103,matrix],[320,103,saturation],[450,103,perceptual],
  [44,12,alternate],[184,12,white],[320,12,perceptual],[450,12,relative],
].map(([x,y,color,comparePoppler=true])=>({x,y:height-y,color,comparePoppler}));
export function assertIccPixels(getPixel,name,tolerance=8,poppler=false){
  const failures=iccProbes.flatMap(point=>{
    if (poppler && !point.comparePoppler) return [];
    const actual=getPixel(point.x,point.y);
    return actual[3]===255 && point.color.every((expected,i)=>Math.abs(actual[i]-expected)<=tolerance) ? [] : [{...point,actual}];
  });
  assert.deepEqual(failures,[],name);
}
export function buildIccFixture(input){
  const content=[
    '1 1 1 rg 0 0 545 310 re f',
    'q /IntentProfile cs '+color+' sc /Perceptual ri',
    area(10,180),
    'q /Saturation ri '+area(145,180)+' Q',
    area(280,180),
    '/RelativeColorimetric ri '+area(415,180),
    '/Proof gs '+area(10,54),
    '/MatrixProfile cs '+color+' sc '+area(145,54)+' Q',
    'q 119 0 0 75 280 54 cm /Patch Do Q',
    'q 415 54 119 75 re W n /Perceptual ri /Ramp sh Q',
    'q /Broken cs '+color+' sc 10 5 119 26 re f Q',
    'q /Perceptual ri /IntentProfile cs '+color+' sc 280 5 119 26 re f Q',
    'q /AbsoluteColorimetric ri /IntentProfile cs '+color+' sc 415 5 119 26 re f Q',
    ...labels.map(([x,y,title])=>`q 0 g BT /Caption 8 Tf ${x} ${y} Td (${title}) Tj ET Q`),
  ].join('\n');
  const resources='/Resources << /Font << /Caption 5 0 R >> /ColorSpace << '
    +'/IntentProfile [/ICCBased 6 0 R] /MatrixProfile [/ICCBased 7 0 R] /Broken [/ICCBased 8 0 R] >> '
    +'/ExtGState << /Proof << /RI /Perceptual >> >> /XObject << /Patch 9 0 R >> /Shading << /Ramp 10 0 R >> >>';
  return packagePdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${resources} /Contents 4 0 R >>`,
    stream('',content),'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    stream('/N 3 /Alternate /DeviceRGB',input.intents),
    stream('/N 3 /Alternate /DeviceRGB',input.matrix),
    stream('/N 3 /Alternate /DeviceRGB','A synthetic profile with no ICC signature'),
    stream('/Type /XObject /Subtype /Image /ColorSpace [/ICCBased 6 0 R] /Width 2 /Height 2 /BitsPerComponent 8 /Intent /Saturation',
      Buffer.from([179,115,61,179,115,61,179,115,61,179,115,61])),
    '<< /ShadingType 2 /Coords [412 50 539 140] /Extend [true true] /ColorSpace [/ICCBased 6 0 R] /Function '
      +'<< /FunctionType 2 /N 1 /Domain [0 1] /C0 [ '+color+' ] /C1 [ '+color+' ] >> >>',
  ]);
}
if(resolve(process.argv[1]??'')===fileURLToPath(import.meta.url)){
  const dir=process.argv[2];
  writeFileSync(join(resolve(process.argv[3]),iccFixture),buildIccFixture({
    intents:readFileSync(join(dir,'intents.icc')),matrix:readFileSync(join(dir,'matrix.icc')),
  }));
}
