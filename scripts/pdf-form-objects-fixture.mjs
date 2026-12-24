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

export const formFixture = 'pdf-84-shared-form-instance-resources.pdf';
export { width, height } from './pdf-vector-objects-fixture.mjs';
import { width, height } from './pdf-vector-objects-fixture.mjs';
const red = [184, 54, 31], blue = [38, 61, 191], green = [0, 153, 64], violet = [153, 26, 204];
export const formProbes = {
  source:[[64, 198, red], [210, 198, red], [114, 177, blue], [260, 177, blue], [75, 58, [255, 255, 255]]],
  private:[[64, 198, green], [210, 198, red], [114, 177, blue], [260, 177, blue]],
  authored:[[75, 58, violet], [195, 58, violet]],
};
export const reusable = {shape:'triangle', x:42, y:34, width:70, height:62, fillColor:[0.6, 0.1, 0.8]};
export const repeated = {x:162, y:34};

function stream(contents, dictionary = '') {
  return `<< ${dictionary} /Length ${Buffer.byteLength(contents)} >>\nstream\n${contents}\nendstream`;
}

export function buildFormFixture() {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Contents [4 0 R 5 0 R 4 0 R] /Resources << /XObject << /Panel 6 0 R >> >> >>`,
    stream('q 1 0 0 1 32 162 cm /Panel Do Q\n'),
    stream('1 0 0 1 146 0 cm\n'),
    stream('.72 .21 .12 rg 0 0 94 68 re f\nq /Accent gs 1 0 0 1 73 8 cm /Badge Do Q\n',
      '/Type /XObject /Subtype /Form /BBox [0 0 94 68] /Resources 7 0 R'),
    '<< /XObject << /Badge 8 0 R >> /ExtGState << /Accent 9 0 R >> >>',
    stream('.15 .24 .75 rg 0 0 16 16 re f\n', '/Type /XObject /Subtype /Form /BBox [0 0 16 16] /Resources 10 0 R'),
    '<< /Type /ExtGState /CA 1 /ca 1 >>',
    '<< /ProcSet [/PDF] >>',
  ];
  const parts = [Buffer.from('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n', 'latin1')];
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
  writeFileSync(join(resolve(process.argv[2]), formFixture), buildFormFixture());
}
