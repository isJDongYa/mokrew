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
import { createHash } from 'node:crypto';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import assert from 'node:assert/strict';

// Three calls, the second in the first page is the target. Both pages also
// share one page content stream, which cannot be edited without isolation.
export function numberedFormFixture(nested=false,rotated=false) {
  const stream=(body,dict='')=>'<< '+dict+' /Length '+body.length+' >>\nstream\n'+body+'endstream';
  const form='/Type /XObject /Subtype /Form /BBox '+(rotated?'[0 0 164 108]':'[0 0 148 52]');
  const text=rotated?'1 g BT /F1 17 Tf 0.965925826 0.258819045 -0.258819045 0.965925826 16 14 Tm (ROTATED 27) Tj ET\n'
    :'BT /F1 22 Tf 1 0 0 1 8 14 Tm (CARD 417) Tj ET\n';
  const parent=rotated?'0.978147601 0.207911691 -0.207911691 0.978147601 10 2':'1 0 0 1 2 0';
  const paint=rotated?'q 0.09 0.14 0.22 rg 0 0 480 300 re f Q\n':'';
  const resources='/Resources << /Font << /F1 5 0 R >> /XObject << /Card '+(nested?10:6)+' 0 R >> >>';
  const page='/Type /Page /Parent 2 0 R /MediaBox [0 0 480 300] '+resources+(rotated?' /Rotate 90 /CropBox [20 20 460 280] /UserUnit 1.25':'');
  const left='q 1 0 0 1 52 158 cm /Card Do Q\n';
  const defs=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>',
    '<< '+page+' /Contents [7 0 R 9 0 R] >>',
    '<< '+page+' /Contents [8 0 R 9 0 R] >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    stream(text,form+' /Resources << /Font << /F1 5 0 R >> >>'),
    stream(paint+left+'q 1 0 0 1 264 158 cm /Card Do Q\n'),
    stream(paint+left),
    stream('BT /F1 12 Tf 54 36 Td (SAME FOOTER) Tj ET\n'),
  ];
  if(nested)defs.push(stream('q '+parent+' cm /Inner Do Q\n',form+' /Resources << /XObject << /Inner 6 0 R >> >>'));
  let data='%PDF-1.7\n';
  const offsets=defs.map((value,i)=>{
    const offset=data.length;
    data+=(i+1)+' 0 obj\n'+value+'\nendobj\n';
    return String(offset).padStart(10,'0')+' 00000 n \n';
  });
  const end=data.length,size=defs.length+1;
  data+='xref\n0 '+size+'\n0000000000 65535 f \n'+offsets.join('')+'trailer\n<< /Root 1 0 R /Size '+size+' >>\nstartxref\n'+end+'\n%%EOF\n';
  const bytes=Buffer.from(data,'ascii');
  const sha=createHash('sha256').update(bytes).digest('hex');
  const name='arch07-form-text-'+sha.slice(0,12)+'.pdf';
  return {name,sha,bytes};
}

if(import.meta.main){
  const folder=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf');
  for(const fixture of [numberedFormFixture(),numberedFormFixture(true),numberedFormFixture(true,true)]){
    const file=join(folder,fixture.name);
    if(!existsSync(file))writeFileSync(file,fixture.bytes,{flag:'wx'});
    assert.deepEqual(readFileSync(file),fixture.bytes);
    console.log(fixture.name);
  }
}
