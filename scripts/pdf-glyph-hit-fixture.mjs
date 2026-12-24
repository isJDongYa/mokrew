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
import { readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const glyphHitFixture = 'pdf-65-native-affine-glyph-hit.pdf';
export const width=460;
export const height=260;
export const expectedHits=[
  {font:'EchoAtlasFixture-Regular',x:90.5,y:193.2,glyph:0,color:[48,115,71]},
  {font:'EchoAtlasFixture-Regular',x:92.0,y:182.0,glyph:-1,color:[255,255,255]},
  {font:'Stencil',x:259,y:77,glyph:0,color:[46,97,163]},
  {font:'Stencil',x:269.8,y:81.2,glyph:-1,color:[255,255,255]},
  {font:'Stencil',x:290,y:80.5,glyph:1,color:[46,97,163]},
];
const latin=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
function stream(data, dictionary='') {
  const payload=latin(data);
  return Buffer.concat([latin(`<< ${dictionary} /Length ${payload.length} >>\nstream\n`),payload,latin('\nendstream')]);
}
export function buildGlyphHitFixture(font) {
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Resources << /Font << /Outline 5 0 R /Stencil 8 0 R >> >> /Contents 4 0 R >>`,
    stream(['1 1 1 rg 0 0 460 260 re f',
      '.19 .45 .28 rg BT /Outline 84 Tf 1 .28 .72 1 44 145 Tm (AB) Tj ET',
      '.18 .38 .64 rg BT /Stencil 66 Tf 1 .42 .55 1 230 36 Tm (AB) Tj ET'].join('\n')),
    '<< /Type /Font /Subtype /TrueType /BaseFont /EchoAtlasFixture-Regular /FirstChar 65 /LastChar 66 /Widths [600 600] /Encoding /WinAnsiEncoding /FontDescriptor 6 0 R >>',
    '<< /Type /FontDescriptor /FontName /EchoAtlasFixture-Regular /Flags 32 /FontBBox [0 -200 600 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /StemV 60 /FontFile2 7 0 R >>',
    stream(font,'/Length1 '+font.length),
    '<< /Type /Font /Subtype /Type3 /Name /Stencil /FontBBox [0 0 600 660] /FontMatrix [.001 0 0 .001 0 0] /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [600 600] /CharProcs << /A 9 0 R /B 10 0 R >> /Resources << >> >>',
    stream('600 0 0 0 600 660 d1 52 0 150 660 re 380 0 160 660 re 175 250 260 100 re f'),
    stream('600 0 0 0 600 660 d1 52 0 160 660 re 180 60 360 90 re 180 284 330 100 re 180 510 360 100 re f'),
  ];
  const bytes=[latin('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  let size=bytes[0].length;
  const xref=['0000000000 65535 f '];
  for(const [index,body] of objects.entries()) {
    xref.push(String(size).padStart(10,'0')+' 00000 n ');
    const serialized=Buffer.concat([latin(`${index+1} 0 obj\n`),latin(body),latin('\nendobj\n')]);
    bytes.push(serialized);
    size += serialized.length;
  }
  bytes.push(latin(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${size}\n%%EOF\n`));
  return Buffer.concat(bytes);
}

if (process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[3]),glyphHitFixture),buildGlyphHitFixture(readFileSync(process.argv[2])));
}
