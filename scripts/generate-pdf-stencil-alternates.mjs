import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';

const target=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-stencil-alternates');
mkdirSync(target,{recursive:true});
const ascii=text=>Buffer.from(text,'ascii');
const stream=(body,entries='')=>{
  const data=typeof body==='string'?ascii(body):body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`),data,ascii('\nendstream')]);
};
const stencil=(rows,decode='0 1',entries='')=>stream(deflateSync(Buffer.from(rows)),
  `/Type /XObject /Subtype /Image /Width 8 /Height 8 /ImageMask true /BitsPerComponent 1 /Decode [${decode}] /Filter /FlateDecode ${entries}`);
const stripe=(top,bottom)=>[top,top,top,top,bottom,bottom,bottom,bottom];
const objects=[
  '<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [10 0 R 11 0 R] /D << /Name (Stencil versions) /BaseState /ON /Order [10 0 R 11 0 R] >> >> >>',
  '<< /Type /Pages /Count 2 /Kids [3 0 R 12 0 R] >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 195 110] /Resources << /XObject << /Stencil 5 0 R >> >> /Contents 4 0 R >>',
  stream('0.9 g 0 0 195 110 re f\nq 72 0 0 72 12 15 cm 0.75 0.25 0.125 rg /Stencil Do Q\nq 72 0 0 72 105 15 cm 0.125 0.50 0.75 rg /Stencil Do Q\n'),
  stencil(stripe(0x0f,0x0f),'0 1','/Alternates 6 0 R'),
  '[<< /Image 7 0 R /OC 10 0 R >> << /Image 8 0 R /OC 11 0 R >> << /Image 9 0 R /DefaultForPrinting true >>]',
  stencil(stripe(0,255)),
  stencil(stripe(0,255),'1 0'),
  stencil(stripe(0x0f,0xf0)),
  '<< /Type /OCG /Name (Stencil upper half) >>',
  '<< /Type /OCG /Name (Stencil lower half) >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 88 60] /Resources << >> /Contents 13 0 R >>',
  stream('0.25 g 10 12 52 35 re f\n'),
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
const body=Buffer.concat(parts);
const id=createHash('sha256').update(body).digest('hex').slice(0,32);
const rows=offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n \n').join('');
const xref=ascii(`xref\n0 ${offsets.length+1}\n0000000000 65535 f \n${rows}trailer\n<< /Size ${offsets.length+1} /Root 1 0 R /ID [<${id}> <${id}>] >>\nstartxref\n${length}\n%%EOF\n`);
writeFileSync(join(target,'pdf20-stencil-alternates.pdf'),Buffer.concat([body,xref]));
