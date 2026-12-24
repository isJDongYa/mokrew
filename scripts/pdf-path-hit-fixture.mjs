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
import { realpathSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const pathHitFixture='pdf-71-native-free-path-source.pdf';
export const width=535,height=378;
export const targets=[
  {x:109,y:326,operator:'f*',color:[177,52,41]},
  {x:153,y:287,operator:null,color:[255,255,255]},
  {x:334,y:294,operator:'S',color:[26,77,171]},
  {x:351,y:294,operator:null,color:[255,255,255]},
  {x:85,y:95,operator:'f',color:[51,145,118]},
  {x:185,y:95,operator:null,color:[255,255,255]},
];
const latin=value=>Buffer.from(value,'latin1');
function stream(contents) {return `<< /Length ${latin(contents).length} >>\nstream\n${contents}\nendstream`;}
export function buildPathHitFixture(){
  const main=[
    `1 1 1 rg 0 0 ${width} ${height} re f`,
    'q 1 0 0 1 7 3 cm .694 .204 .161 rg',
    '78 237 m 195 237 l 218 304 207 349 159 347 c 91 347 l 79 301 l h',
    '125 256 45 56 re f* Q',
    'q .10 .30 .67 RG 8 w [20 15] 0 d 324 294 m 504 294 l S Q',
  ].join('\n');
  const second=[
    'q 35 54 115 72 re W n .20 .568 .463 rg',
    '20 30 m 210 30 l 210 135 l 20 135 l h f Q',
  ].join('\n');
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Contents [4 0 R 5 0 R] >>`,
    stream(main),stream(second),
  ];
  const parts=[latin('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const xref=['0000000000 65535 f '];
  let size=parts[0].length;
  for(const [index,value] of objects.entries()) {
    xref.push(String(size).padStart(10,'0')+' 00000 n ');
    const object=latin(`${index+1} 0 obj\n${value}\nendobj\n`);
    parts.push(object);
    size+=object.length;
  }
  parts.push(latin(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${size}\n%%EOF\n`));
  return Buffer.concat(parts);
}

if(process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)){
  writeFileSync(join(resolve(process.argv[2]),pathHitFixture),buildPathHitFixture());
}
