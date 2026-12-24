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
import { readFileSync,realpathSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { deflateSync } from 'node:zlib';

export const overprintFixture='pdf-78-native-overprint-and-spot-proof.pdf';
export const width=310,height=190;
export const points={ordinary:[75,85],overprint:[135,85],spot:[198,85],yellow:[250,85]};
const fmt=value=>Buffer.isBuffer(value) ? value : Buffer.from(value,'latin1');
function stream(dict,body){
  const bytes=fmt(body);
  return Buffer.concat([fmt(`<< ${dict} /Length ${bytes.length} >>\nstream\n`),bytes,fmt('\nendstream')]);
}

export function buildOverprintFixture(profile) {
  const contents=[
    '0 0 1 0 k 30 45 250 100 re f',
    'q /Zero gs 1 0 0 0 k 48 65 49 48 re f Q',
    'q /One gs 1 0 0 0 k 109 65 49 48 re f Q',
    'q /One gs /Spot cs 1 scn 173 65 49 48 re f Q',
  ].join('\n');
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R /OutputIntents [9 0 R] >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Contents 4 0 R /Resources << /ExtGState << /Zero 5 0 R /One 6 0 R >> /ColorSpace << /Spot [/Separation /EchoMagentaInk /DeviceCMYK 7 0 R] >> >> >>`,
    stream('',contents),
    '<< /Type /ExtGState /OP false /op false /OPM 0 >>',
    '<< /Type /ExtGState /OP true /op true /OPM 1 >>',
    '<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [0 1 0 0] /N 1 >>',
    stream('/N 4 /Alternate /DeviceCMYK /Filter /FlateDecode',deflateSync(profile)),
    '<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (Echo process plates) /DestOutputProfile 8 0 R >>',
  ];
  const header=fmt('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n');
  const body=[header];
  const xref=['0000000000 65535 f '];
  let size=header.length;
  for(const [index,object] of objects.entries()){
    xref.push(String(size).padStart(10,'0')+' 00000 n ');
    const bytes=Buffer.concat([fmt(`${index+1} 0 obj\n`),fmt(object),fmt('\nendobj\n')]);
    body.push(bytes);
    size+=bytes.length;
  }
  body.push(fmt(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${size}\n%%EOF\n`));
  return Buffer.concat(body);
}
if (process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[3]),overprintFixture),buildOverprintFixture(readFileSync(process.argv[2])));
}
