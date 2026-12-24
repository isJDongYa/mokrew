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

export const objectPickFixture = 'pdf-86-native-object-selection.pdf';
export const width=410, height=310;
export const picks={
  path:[56,210,[185,38,56]],
  form:[192,218,[23,150,66]],
  image:[315,202,[43,79,212]],
  distant:[58,77,[114,65,151]],
};
const stream=(body,dictionary='')=>`<< ${dictionary} /Length ${Buffer.byteLength(body)} >>\nstream\n${body}\nendstream`;

export function buildObjectPickFixture() {
  const pageProgram=[
    'q .72549 .14902 .219608 rg 36 176 m 110 176 l 67 244 l h f Q',
    'q 1 0 0 1 152 182 cm /Plate Do Q',
    'q 75 0 0 62 276 175 cm /Tile Do Q',
    'q .447059 .254902 .592157 rg 29 55 m 110 55 l 110 100 l 29 100 l h f Q',
  ].join('\n');
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Contents 4 0 R /Resources << /XObject << /Plate 5 0 R /Tile 6 0 R >> >> >>`,
    stream(pageProgram),
    stream('.090196 .588235 .258824 rg 0 0 77 60 re f','/Type /XObject /Subtype /Form /BBox [0 0 77 60] /Resources << >>'),
    stream('2B4FD4>', '/Type /XObject /Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Filter /ASCIIHexDecode'),
  ];
  const parts=[Buffer.from('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n','latin1')];
  const xref=['0000000000 65535 f '];
  let position=parts[0].length;
  for (const [index,value] of objects.entries()) {
    const piece=Buffer.from(`${index+1} 0 obj\n${value}\nendobj\n`);
    xref.push(String(position).padStart(10,'0')+' 00000 n ');
    parts.push(piece);
    position+=piece.length;
  }
  parts.push(Buffer.from(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${position}\n%%EOF\n`));
  return Buffer.concat(parts);
}

if(process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[2]),objectPickFixture),buildObjectPickFixture());
}
