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
import {createHash} from 'node:crypto';
import {existsSync,writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

// The selected X shares an operand with a retained A and has kerning on
// the other side. The second sample adds an unclassified paint operation.
export function rotatedArray(unknown=false) {
  const stream='q BT /F1 24 Tf 0.891006524 0.4539905 -0.4539905 0.891006524 60 96 Tm\n'+
    '[(LEFT) -335 (AX) 75 (B) -315 (RIGHT)] TJ ET Q\n'+(unknown?'q 134 142 6 6 UnclassifiedPaint Q\n':'');
  const entries=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 460 310] /CropBox [20 20 440 290] /Rotate 90 '+
      '/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    '<< /Length '+stream.length+' >>\nstream\n'+stream+'endstream'
  ];
  let source='%PDF-1.7\n';
  const offsets=entries.map((v,i)=>{
    const offset=String(source.length).padStart(10,'0');
    source+=(i+1)+' 0 obj\n'+v+'\nendobj\n';
    return offset+' 00000 n \n';
  });
  const table=source.length;
  source+='xref\n0 6\n0000000000 65535 f \n'+offsets.join('')+'trailer\n<< /Root 1 0 R /Size 6 >>\nstartxref\n'+table+'\n%%EOF\n';
  const bytes=Buffer.from(source,'ascii');
  const digest=createHash('sha256').update(bytes).digest('hex');
  return {name:'arch07-array-'+digest.slice(0,14)+'.pdf',digest,bytes};
}
export const inputs=[
  ['array',rotatedArray().name,[134,142,6,6]],
  ['ligature','pdf-ui-ligature-native-hit-20261210.pdf',[40,112,32,61]],
  ['layers','pdf-core-mokrew-k195-198-duplicated-private-20261214-8e32.pdf',[53,221,165,31]],
  ['screen','pdf-core-mokrew-k196-alternate-thumb-20261214-b637.pdf',[20,20,80,80]],
  ['unknown',rotatedArray(true).name,[134,142,6,6]]
];
if(import.meta.main){
  for(const {name,bytes} of [rotatedArray(),rotatedArray(true)]){
    const filename=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf',name);
    if(!existsSync(filename))writeFileSync(filename,bytes,{flag:'wx'});
    assert.deepEqual(readFileSync(filename),bytes);
    console.log(name);
  }
}
