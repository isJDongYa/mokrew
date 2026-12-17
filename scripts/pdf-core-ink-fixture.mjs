import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import assert from 'node:assert/strict';
import {overprintFixture} from './pdf-overprint-fixture.mjs';

export const fixture='pdf-core-mokrew-k077-plates-20261214-0bb7.pdf';
const stream=body=>'<< /Length '+body.length+' >>\nstream\n'+body+'\nendstream';
const first=[
  '0 0 1 0 k 0 0 340 100 re f',
  'q /One gs /Mix cs 1 0 scn 10 20 40 60 re f 0 1 scn 60 20 40 60 re f 1 1 scn 110 20 40 60 re f Q',
  'q /One gs /Ice cs 1 scn 160 20 40 60 re f Q',
  'q /Zero gs 1 0 0 0 k 210 20 40 60 re f Q',
  'q /One gs 1 0 0 0 K 16 w 270 0 m 270 100 l S Q',
  'q /Void cs 1 scn 290 20 40 60 re f Q',
].join('\n');
export function buildPlates(input){
  const embedded=input.toString('latin1').split('\n8 0 obj\n')[1]?.split('\nendobj\n')[0];
  assert.ok(embedded?.startsWith('<< /N 4'));
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R /OutputIntents [9 0 R] >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 10 0 R] /MediaBox [0 0 340 100] /Resources << '+
      '/ExtGState << /One 5 0 R /Zero 6 0 R /Blend << /BM /Multiply >> >> /ColorSpace << '+
      '/Mix [/DeviceN [/Ocean /Rose] /DeviceCMYK 7 0 R] /Ice [/Separation /Ice /DeviceRGB 12 0 R] '+
      '/Void [/Separation /None /DeviceRGB 12 0 R] >> >> >>',
    '<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>',stream(first),
    '<< /Type /ExtGState /OP true /op true /OPM 1 >>',
    '<< /Type /ExtGState /OP true /op true /OPM 0 >>',
    '<< /FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1 0 1] /Length 7 >>\nstream\n{ 0 0 }\nendstream',embedded,
    '<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (Process plus three spots) /DestOutputProfile 8 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 11 0 R >>',stream('q /Blend gs 0 0 1 0 k 10 20 40 60 re f Q'),
    '<< /FunctionType 2 /Domain [0 1] /C0 [1 1 1] /C1 [0 1 1] /N 1 >>',
  ];
  let pdf='%PDF-1.7\n%\xe2\xe3\xcf\xd3\n',entries='0000000000 65535 f \n';
  for(const [i,value] of objects.entries()){
    entries+=String(pdf.length).padStart(10,'0')+' 00000 n \n';
    pdf+=i+1+' 0 obj\n'+value+'\nendobj\n';
  }
  const count=objects.length+1;
  return Buffer.from(pdf+'xref\n0 '+count+'\n'+entries+'trailer\n<< /Root 1 0 R /Size '+count+' >>\nstartxref\n'+pdf.length+'\n%%EOF\n','latin1');
}
if(import.meta.main)writeFileSync(join(process.argv[2],fixture),
  buildPlates(readFileSync(join(process.argv[2],overprintFixture))),{flag:'wx'});
