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

export const readingFixture='pdf-61-native-tagged-copy-and-reading-order.pdf';
export const width=420;
export const height=335;
export const taggedText=['First 读 sequence','Second named property','Vector witness','Structure-tree replacement'];
export const inferredText=['A','B','AA','BA'];
export const rotatedText=['AA','BA'];
export const evidenceProbes=[
  [[37,258,[0,0,0]],[44,263,[255,255,255]],[283,78,[0,0,0]],[63,162,[155,49,87]],[217,102,[0,0,0]]],
  [[37,254,[0,0,0]],[126,254,[0,0,0]],[37,178,[0,0,0]],[37,86,[0,0,0]]],
  [[254,383,[0,0,0]],[86,383,[0,0,0]],[60,383,[255,255,255]]],
  [[36,246,[0,0,0]],[78,246,[255,255,255]],[285,157,[0,0,0]]],
];
const fmt=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
function stream(dict,value){
  const data=fmt(value);
  return Buffer.concat([fmt(`<< ${dict} /Length ${data.length} >>\nstream\n`),data,fmt('\nendstream')]);
}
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
const text=(value,x,y)=>`0 g BT /Glyphs 40 Tf 1 0 0 1 ${x} ${y} Tm (${value}) Tj ET`;
const encoded=value=>'<FEFF'+Buffer.from(value,'utf16le').swap16().toString('hex').toUpperCase()+'>';
const paper='1 1 1 rg 0 0 420 335 re f\n';
export function assertReadingPixels(sample,number,label){
  const failed=[];
  for(const [x,y,color] of evidenceProbes[number-1]){
    const actual=sample(x,(number===3?width:height)-y);
    if(actual[3]!==255 || color.some((channel,i)=>Math.abs(channel-actual[i])>10)) failed.push({x,y,color,actual});
  }
  assert.deepEqual(failed,[],label);
}
export function buildReadingFixture(font){
  const resources='/Resources << /Font << /Glyphs 11 0 R >> /Properties << /ReadSecond 12 0 R >> >>';
  const first=paper+[
    '/P /ReadSecond BDC',text('B',273,65),'EMC',
    '/Artifact BMC',text('BBB',250,293),'EMC',
    '/P << /MCID 0 /ActualText '+encoded(taggedText[0])+' >> BDC',text('A',31,250),'EMC',
    '/Figure << /MCID 2 /ActualText (Vector witness) >> BDC .608 .192 .341 rg 40 141 61 30 re f EMC',
    '/Span << /MCID 3 >> BDC',text('BA',209,90),'EMC',
  ].join('\n');
  const second=paper+[text('BA',30,79),text('B',120,247),text('A',30,247),text('AA',30,170)].join('\n');
  const third=paper+[text('BA',30,79),text('AA',30,247)].join('\n');
  const mixed=paper+[text('AA',30,239),'0 g BT /Glyphs 40 Tf 0 1 -1 0 295 145 Tm (B) Tj ET'].join('\n');
  const elem=(role,k)=>`<< /Type /StructElem /S /${role} /P 15 0 R /Pg 3 0 R /K ${k} >>`;
  return packagePdf([
    '<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 14 0 R /Lang (en) >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R 20 0 R] /Count 4 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 420 335] ${resources} /StructParents 0 /Contents 6 0 R >>`,
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 420 335] ${resources} /Contents 7 0 R >>`,
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 420 335] ${resources} /Rotate 90 /Contents 8 0 R >>`,
    stream('',first),stream('',second),stream('',third),
    '<< /Type /FontDescriptor /Flags 32 /FontName /EchoAtlasFixture-Regular /FontBBox [0 -200 600 800] /Ascent 800 /Descent -200 /CapHeight 620 /ItalicAngle 0 /StemV 70 /FontFile2 10 0 R >>',
    stream('/Length1 '+font.length,font),
    '<< /Type /Font /Subtype /TrueType /BaseFont /EchoAtlasFixture-Regular /FirstChar 65 /LastChar 66 /Widths [600 600] /Encoding /WinAnsiEncoding /FontDescriptor 9 0 R >>',
    '<< /MCID 1 /ActualText '+encoded(taggedText[1])+' >>',
    '<< /Nums [0 [16 0 R 17 0 R 18 0 R 19 0 R]] >>',
    '<< /Type /StructTreeRoot /K 15 0 R /ParentTree 13 0 R /ParentTreeNextKey 1 >>',
    '<< /Type /StructElem /S /Document /P 14 0 R /K [16 0 R 17 0 R 18 0 R 19 0 R] >>',
    elem('P',0),elem('P',1),elem('Figure',2),
    '<< /Type /StructElem /S /Span /P 15 0 R /Pg 3 0 R /K 3 /ActualText '+encoded(taggedText[3])+' >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 420 335] ${resources} /Contents 21 0 R >>`,
    stream('',mixed),
  ]);
}
if(resolve(process.argv[1]??'')===fileURLToPath(import.meta.url)){
  writeFileSync(join(resolve(process.argv[3]),readingFixture),buildReadingFixture(readFileSync(process.argv[2])));
}
