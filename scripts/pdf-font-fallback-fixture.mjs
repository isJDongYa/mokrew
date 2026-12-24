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
import { realpathSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const fallbackFixture = 'pdf-62-native-font-substitution-and-skew.pdf';
export const width = 460;
export const height = 260;
export const fallbackText = 'MISSING FONT';
export const requestedFamily = 'EchoAbsentFixture-SansBoldItalic';
export const fallbackInk = [30, 164, 205, 215];
export const skewInk = [247, 42, 328, 114];
const latin = value => Buffer.from(value, 'latin1');
const content = (commands) => `<< /Length ${latin(commands).length} >>\nstream\n${commands}\nendstream`;

export function buildFallbackFixture() {
  const commands = [
    '1 1 1 rg 0 0 460 260 re f 0 g',
    `BT /Missing 24 Tf 1 0 0 1 31 176 Tm (${fallbackText}) Tj ET`,
    'BT /Established 13 Tf 1 0 0 1 31 138 Tm (Standard font control) Tj ET',
    '.18 .38 .64 rg BT /Stencil 66 Tf 1 .42 .55 1 230 36 Tm (AB) Tj ET',
  ].join('\n');
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 460 260] /Resources << /Font << /Missing 5 0 R /Established 7 0 R /Stencil 8 0 R >> >> /Contents 4 0 R >>',
    content(commands),
    `<< /Type /Font /Subtype /TrueType /BaseFont /${requestedFamily} /FirstChar 32 /LastChar 84 /Widths [${'610 '.repeat(53)}] /Encoding /WinAnsiEncoding /FontDescriptor 6 0 R >>`,
    `<< /Type /FontDescriptor /FontName /${requestedFamily} /Flags 96 /FontBBox [-45 -220 1130 940] /ItalicAngle -12 /Ascent 790 /Descent -220 /CapHeight 700 /StemV 100 /MissingWidth 610 >>`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    '<< /Type /Font /Subtype /Type3 /Name /Stencil /FontBBox [0 0 600 660] /FontMatrix [.001 0 0 .001 0 0] /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [600 600] /CharProcs << /A 9 0 R /B 10 0 R >> /Resources << >> >>',
    content('600 0 0 0 600 660 d1 52 0 150 660 re 380 0 160 660 re 175 250 260 100 re f'),
    content('600 0 0 0 600 660 d1 52 0 160 660 re 180 60 360 90 re 180 284 330 100 re 180 510 360 100 re f'),
  ];
  const bytes = [latin('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  let size = bytes[0].length;
  const offsets = ['0000000000 65535 f '];
  for (const [index, object] of objects.entries()) {
    offsets.push(String(size).padStart(10, '0') + ' 00000 n ');
    const encoded = latin(`${index+1} 0 obj\n${object}\nendobj\n`);
    bytes.push(encoded);
    size += encoded.length;
  }
  bytes.push(latin(`xref\n0 ${offsets.length}\n${offsets.join('\n')}\ntrailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${size}\n%%EOF\n`));
  return Buffer.concat(bytes);
}

if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[2]), fallbackFixture), buildFallbackFixture());
}
