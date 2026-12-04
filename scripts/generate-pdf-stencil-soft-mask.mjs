import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';

const target=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-stencil-soft-mask');
mkdirSync(target,{recursive:true});
const ascii=text=>Buffer.from(text,'ascii');
const stream=(body,entries='')=>{
  const data=typeof body==='string'?ascii(body):body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`),data,ascii('\nendstream')]);
};
const stencil=entries=>stream(deflateSync(Buffer.alloc(8,0x0f)),
  `/Type /XObject /Subtype /Image /Width 8 /Height 8 /ImageMask true /BitsPerComponent 1 /Filter /FlateDecode ${entries}`);
const gray=Buffer.alloc(16*16,255);
gray.fill(128,0,16*8);
const objects=[
  '<< /Type /Catalog /Pages 2 0 R >>',
  '<< /Type /Pages /Count 2 /Kids [3 0 R 11 0 R] >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 263 112] /Resources << /XObject << /Stencil 5 0 R >> /ExtGState << /Reduced 8 0 R /Active 9 0 R >> >> /Contents 4 0 R >>',
  stream('0.9 g 0 0 263 112 re f\n'
    +'q /Reduced gs 70 0 0 75 10 15 cm 0.75 0.25 0.125 rg /Stencil Do Q\n'
    +'q /Active gs\nq 70 0 0 75 91 15 cm 0.125 0.50 0.75 rg /Stencil Do Q\n'
    +'q 0.125 0.50 0.75 rg 173 15 35 75 re f Q\nQ\n'),
  stencil('/SMask 6 0 R'),
  stream(deflateSync(gray),'/Type /XObject /Subtype /Image /Width 16 /Height 16 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode'),
  stencil(''),
  '<< /Type /ExtGState /ca 0.75 >>',
  '<< /Type /ExtGState /SMask << /Type /Mask /S /Alpha /G 10 0 R >> >>',
  stream('1 g 173 15 70 35 re f\n','/Type /XObject /Subtype /Form /BBox [0 0 263 112] /Resources << >> /Group << /S /Transparency /CS /DeviceGray /I true >>'),
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 88 60] /Resources << /XObject << /Plain 7 0 R >> >> /Contents 12 0 R >>',
  stream('0.25 g 10 12 52 35 re f\nq 28 0 0 28 15 16 cm 0.75 0.25 0.125 rg /Plain Do Q\n'),
];
const header=Buffer.from('%PDF-2.0\n%\xe2\xe3\xcf\xd3\n','latin1');
const parts=[header];
const offsets=[];
let length=header.length;
for (const [index,value] of objects.entries()){
  offsets.push(length);
  const object=Buffer.concat([ascii(`${index+1} 0 obj\n`),typeof value==='string'?ascii(value):value,ascii('\nendobj\n')]);
  parts.push(object);
  length+=object.length;
}
const id=createHash('sha256').update(Buffer.concat(parts)).digest('hex').slice(0,32);
const rows=offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n \n').join('');
const xref=ascii(`xref\n0 ${offsets.length+1}\n0000000000 65535 f \n${rows}trailer\n<< /Size ${offsets.length+1} /Root 1 0 R /ID [<${id}> <${id}>] >>\nstartxref\n${length}\n%%EOF\n`);
writeFileSync(join(target,'pdf20-stencil-soft-mask.pdf'),Buffer.concat([...parts,xref]));
