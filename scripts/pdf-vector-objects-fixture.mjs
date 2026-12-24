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

export const vectorFixture = 'pdf-80-native-vector-objects.pdf';
export const vectorAppearanceFixture = 'pdf-83-native-vector-outline-stacking.pdf';
export const width = 410;
export const height = 310;
export const shapeSpecs = [
  { shape:'rectangle', x:110, y:167, width:108, height:74, fillColor:[1, 0, 0], strokeColor:[0, 0, 1], strokeWidth:6 },
  { shape:'ellipse', x:252, y:167, width:104, height:72, fillColor:[0, 0, 1] },
  { shape:'triangle', x:115, y:52, width:99, height:65, fillColor:[1, 0.5, 0] },
  { shape:'line', x:249, y:50, width:100, height:50, strokeColor:[1, 0, 1], strokeWidth:7 },
];
export const originalProbes = [[40, 35, [0, 128, 0]], [110, 35, [255, 255, 255]], [150, 202, [255, 255, 255]]];
export const vectorProbes = [
  [150, 202, [255, 0, 0]], [110, 202, [0, 0, 255]], [304, 202, [0, 0, 255]],
  [257, 172, [255, 255, 255]], [165, 76, [255, 128, 0]], [122, 108, [255, 255, 255]], [299, 75, [255, 0, 255]],
];
export const vectorAppearanceSpecs = [
  { shape:'rectangle', x:104, y:72, width:130, height:95, fillColor:[1, 0, 0] },
  { shape:'ellipse', x:170, y:102, width:95, height:85, fillColor:[0, 0, 1] },
];
export const vectorAppearanceProbes = {
  original:[[40, 89, [31, 128, 46]], [66, 89, [255, 255, 255]], [81, 89, [255, 255, 255]]],
  outline:[[33, 89, [255, 0, 255]], [66, 89, [255, 0, 255]], [81, 89, [255, 255, 255]], [40, 89, [31, 128, 46]]],
  inserted:[[114, 125, [255, 0, 0]], [204, 138, [0, 0, 255]]],
  behind:[[114, 125, [31, 128, 46]], [204, 138, [0, 0, 255]], [148, 123, [255, 0, 0]]],
  front:[[114, 125, [255, 0, 0]], [204, 138, [255, 0, 0]], [253, 147, [0, 0, 255]]],
};

function stream(data) {
  return `<< /Length ${Buffer.byteLength(data)} >>\nstream\n${data}\nendstream`;
}

export function buildVectorFixture() {
  return buildPdf([
    '1 0 0 1 22 12 cm\n0 0 62 49 re W n\n0 .5 0 rg\n',
    '0 0 160 120 re f\n',
  ]);
}

export function buildVectorAppearanceFixture() {
  return buildPdf([
    '0.12 .5 .18 rg\n32 40 m 126 40 l 126 137 l 32 137 l\n65 68 m 96 68 l 96 108 l 65 108 l f*\n',
    '1 0 0 1 262 24 cm\n0 0 54 42 re W n\n0.3 0.5 0.7 rg\n-20 -20 100 90 re f\n',
  ]);
}

function buildPdf(streams) {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Contents [4 0 R 5 0 R] >>`,
    ...streams.map(stream),
  ];
  const parts = [Buffer.from('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n','latin1')];
  const xref = ['0000000000 65535 f '];
  let position = parts[0].length;
  for (const [index, value] of objects.entries()) {
    const object = Buffer.from(`${index + 1} 0 obj\n${value}\nendobj\n`);
    xref.push(String(position).padStart(10, '0') + ' 00000 n ');
    parts.push(object);
    position += object.length;
  }
  parts.push(Buffer.from(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${position}\n%%EOF\n`));
  return Buffer.concat(parts);
}

if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[2]), vectorFixture), buildVectorFixture());
  writeFileSync(join(resolve(process.argv[2]), vectorAppearanceFixture), buildVectorAppearanceFixture());
}
