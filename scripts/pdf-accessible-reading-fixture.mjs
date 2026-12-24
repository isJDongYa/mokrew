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

export const accessibleFixture='pdf-67-native-accessible-reading.pdf';
export const width=460;
export const height=420;
export const savedFieldName='Reviewed shipment reference';
export const fieldName='Shipment reference';
export const probes=[
  [405,178,[217,232,245]], [399,134,[235,245,250]], [412,409,[255,255,255]], [391,51,[245,248,252]],
];
const latin=value=>Buffer.from(value,'latin1');
function stream(data,dict='') {
  return `<< ${dict} /Length ${latin(data).length} >>\nstream\n${data}\nendstream`;
}
const elem=(type,parent,children,extra='')=>`<< /Type /StructElem /S /${type} /P ${parent} 0 R /Pg 3 0 R /K ${children} ${extra} >>`;
const run=(name,id,size,x,y,text)=>`/${name} << /MCID ${id} >> BDC 0 g BT /F ${size} Tf 1 0 0 1 ${x} ${y} Tm (${text}) Tj ET EMC`;

export function buildAccessibleFixture() {
  const surface=[
    '1 1 1 rg 0 0 460 420 re f',
    '0.85 0.91 0.96 rg 42 160 376 32 re f',
    '.92 .96 .98 rg 42 122 376 32 re f',
    run('Lead',0,24,46,370,'Harbor shipment'),
    run('Lbl',1,14,51,322,'1.'),
    run('LBody',2,14,70,322,'Inspect arrival manifest'),
    run('Lbl',3,14,51,284,'2.'),
    run('LBody',4,14,70,284,'Weigh verified cargo'),
    run('TH',5,14,51,171,'Batch'),
    run('TH',6,14,237,171,'Recorded mass'),
    run('TD',7,14,51,132,'Berth 12'),
    run('TD',8,14,237,132,'940 kg'),
  ].join('\n');
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R /Lang (en-US) /MarkInfo << /Marked true >> /StructTreeRoot 6 0 R /AcroForm 23 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 28 0 R] /Count 2 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 460 420] /Resources << /Font << /F 5 0 R >> >> /StructParents 0 /Contents 4 0 R /Annots [24 0 R] /Tabs /S >>',
    stream(surface),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    '<< /Type /StructTreeRoot /K 7 0 R /RoleMap << /Lead /H1 >> /ParentTree 26 0 R /ParentTreeNextKey 2 /IDTree << /Names [(batch-header) 18 0 R (mass-header) 19 0 R] >> >>',
    elem('Document',6,'[8 0 R 9 0 R 16 0 R 27 0 R]'),
    elem('Lead',7,0),
    elem('L',7,'[10 0 R 13 0 R]','/A << /O /List /ListNumbering /Decimal >>'),
    elem('LI',9,'[11 0 R 12 0 R]'),
    elem('Lbl',10,1),
    elem('LBody',10,2),
    elem('LI',9,'[14 0 R 15 0 R]'),
    elem('Lbl',13,3),
    elem('LBody',13,4),
    elem('Table',7,'[17 0 R 20 0 R]'),
    elem('TR',16,'[18 0 R 19 0 R]'),
    elem('TH',17,5,'/ID (batch-header) /A << /O /Table /Scope /Column >>'),
    elem('TH',17,6,'/ID (mass-header) /A << /O /Table /Scope /Column >>'),
    elem('TR',16,'[21 0 R 22 0 R]'),
    elem('TD',20,7,'/A << /O /Table /Headers [(batch-header)] >>'),
    elem('TD',20,8,'/A << /O /Table /Headers [(mass-header)] >>'),
    '<< /Fields [24 0 R] /DR << /Font << /F 5 0 R >> >> /DA (/F 12 Tf 0 g) >>',
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (manifestRef) /TU (${fieldName}) /V (RUN-67) /Rect [42 38 411 64] /P 3 0 R /F 4 /StructParent 1 /AP << /N 25 0 R >> >>`,
    stream('.96 .973 .988 rg 0 0 369 26 re f 0 g BT /F 12 Tf 8 8 Td (RUN-67) Tj ET','/Type /XObject /Subtype /Form /BBox [0 0 369 26] /Resources << /Font << /F 5 0 R >> >>'),
    '<< /Nums [0 [8 0 R 11 0 R 12 0 R 14 0 R 15 0 R 18 0 R 19 0 R 21 0 R 22 0 R] 1 27 0 R] >>',
    elem('Form',7,'<< /Type /OBJR /Obj 24 0 R /Pg 3 0 R >>'),
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 460 420] /Contents 29 0 R >>',
    stream('1 1 1 rg 0 0 460 420 re f .29 .42 .57 rg 35 48 390 310 re f'),
  ];
  const output=[latin('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  let length=output[0].length;
  const xref=['0000000000 65535 f '];
  for(const [index,body] of objects.entries()){
    xref.push(String(length).padStart(10,'0')+' 00000 n ');
    const object=latin(`${index+1} 0 obj\n${body}\nendobj\n`);
    output.push(object);
    length+=object.length;
  }
  output.push(latin(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(output);
}

if (process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[2]),accessibleFixture),buildAccessibleFixture());
}
