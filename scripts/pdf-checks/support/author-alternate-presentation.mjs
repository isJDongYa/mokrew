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
import { sha } from './runtime.mjs';
import {deflateSync} from 'node:zlib';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';

export function build(output) {
const version='1.4';
const filename='pdf-alternate-presentation-harbor-route-v14.pdf';
const resourceName='航线.svg';
const displayName='Harbor alternate route';
const nameBytes=Buffer.from(resourceName).toString('hex');
const svg=`<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="320" height="196" viewBox="0 0 320 196">
  <title>Alternate route / 航线</title>
  <rect width="320" height="196" fill="#e8f3f6"/>
  <rect x="20" y="17" width="280" height="38" fill="#184868"/>
  <path d="M20 153 L98 99 L160 124 L226 78 L300 120 L300 178 L20 178Z" fill="#3f95ac"/>
  <circle cx="152" cy="96" r="18" fill="#f8c34e"/>
  <rect x="224" y="122" width="32" height="32" fill="#cc5a46"/>
</svg>
`;

function stream(data,entries='') {
  const payload=Buffer.from(data);
  return Buffer.concat([Buffer.from(`<< ${entries} /Length ${payload.length} >>\nstream\n`),payload,Buffer.from('\nendstream')]);
}
function pdf() {
  const content=`q
0.909804 0.952941 0.964706 rg
0 0 320 196 re f
0.094118 0.282353 0.407843 rg 20 141 280 38 re f
0.247059 0.584314 0.674510 rg 20 43 m 98 97 l 160 72 l 226 118 l 300 76 l 300 18 l 20 18 l h f
0.972549 0.764706 0.305882 rg 170 100 m 170 109.94 161.94 118 152 118 c 142.06 118 134 109.94 134 100 c 134 90.06 142.06 82 152 82 c 161.94 82 170 90.06 170 100 c f
q 32 0 0 32 224 42 cm /Beacon Do Q
Q\n`;
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R /Names 5 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 196] /Contents 4 0 R /Resources << /XObject << /Beacon 10 0 R >> >> >>',
    stream(content),
    '<< /AlternatePresentations 6 0 R >>',
    `<< /Names [(${displayName}) 7 0 R] >>`,
    `<< /Type /SlideShow /Subtype /Embedded /Resources 8 0 R /StartResource <${nameBytes}> >>`,
    `<< /Kids [9 0 R 11 0 R] >>`,
    '<< /Limits [(beacon.png) (beacon.png)] /Names [(beacon.png) 10 0 R] >>',
    stream(Buffer.from([204,90,70]),'/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8'),
    `<< /Limits [<${nameBytes}> <${nameBytes}>] /Names [<${nameBytes}> 12 0 R] >>`,
    '<< /Type /Filespec /F (route.svg) /EF << /F 13 0 R >> >>',
    stream(deflateSync(svg),'/Type /EmbeddedFile /Subtype /image#2Fsvg+xml /Filter /FlateDecode'),
    '<< /Title (Harbor static route) >>',
  ];
  const chunks=[Buffer.from(`%PDF-${version}\n%\xe2\xe3\xcf\xd3\n`,'latin1')];
  const offsets=[0];
  let length=chunks[0].length;
  for (const [index,body] of objects.entries()) {
    offsets.push(length);
    const object=Buffer.concat([Buffer.from(`${index+1} 0 obj\n`),Buffer.from(body),Buffer.from('\nendobj\n')]);
    chunks.push(object);
    length+=object.length;
  }
  const xref=offsets.slice(1).map(offset=>`${String(offset).padStart(10,'0')} 00000 n \n`).join('');
  chunks.push(Buffer.from(`xref\n0 ${offsets.length}\n0000000000 65535 f \n${xref}trailer\n<< /Size ${offsets.length} /Root 1 0 R /Info 14 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(chunks);
}

const bytes=pdf();
writeFileSync(join(output,filename),bytes);
writeFileSync(join(output,'alternate-presentation-source.json'),JSON.stringify({
  filename, version, displayName, resourceName, sha256:sha(bytes),
  sources:[
    'Adobe PDF 1.7 Reference §9.4, Table 9.32 and Example 9.1 (pp. 786–789)',
    'https://pdf-issues.pdfa.org/32000-2-2020/clause13.html#alt-presentations',
  ],
  description:'Self-contained SVG opening slide stored under an exact UTF-8 virtual filename. The matching fallback PDF route reuses the sibling image XObject.',
},null,2)+'\n');
}
