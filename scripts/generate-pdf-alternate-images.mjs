import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';

const target=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-alternate-image-selection');
mkdirSync(target,{recursive:true});
const ascii=text=>Buffer.from(text,'ascii');
const stream=(body,entries='')=>{
  const data=typeof body==='string'?ascii(body):body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`),data,ascii('\nendstream')]);
};
const image=(rgb,width,height,entries='')=>{
  const pixels=Buffer.alloc(width*height*3);
  for(let i=0;i<pixels.length;i+=3) pixels.set(rgb,i);
  return stream(deflateSync(pixels),`/Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode ${entries}`);
};
const tile=(x,name)=>`q 52 0 0 58 ${x} 12 cm /${name} Do Q\n`;
const table=[
  '<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [13 0 R 14 0 R 15 0 R] /D << /Name (Atlas layers) /BaseState /ON /OFF [15 0 R] /Order [13 0 R 14 0 R 15 0 R] >> >> >>',
  '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 262 82] /Resources << /XObject << /A 5 0 R /B 6 0 R /C 7 0 R /D 8 0 R >> >> /Contents 4 0 R >>',
  stream(tile(12,'A')+tile(74,'B')+tile(136,'C')+tile(198,'D')),
  image([28,89,144],12,12,'/Alternates 16 0 R'),
  image([28,89,144],12,12,'/OC 15 0 R /Alternates 16 0 R'),
  image([28,89,144],12,12,'/OC 14 0 R /Alternates 16 0 R'),
  image([28,89,144],12,12,'/Alternates [<< /Image 12 0 R >> << /Image 11 0 R /OC 15 0 R >>]'),
  image([17,141,84],24,24,'/OC 15 0 R'),
  image([231,162,21],32,32),
  image([194,39,66],48,48),
  image([135,135,135],20,20),
  '<< /Type /OCG /Name (Green survey overlay) >>',
  '<< /Type /OCG /Name (Yellow fallback overlay) >>',
  '<< /Type /OCG /Name (Hidden image gate) >>',
  '[<< /Image 12 0 R >> << /Image 9 0 R /OC 13 0 R >> << /Image 10 0 R /OC 14 0 R >> << /Image 11 0 R /OC 15 0 R /DefaultForPrinting true >>]',
];
for (const [version, suffix] of [['2.0','20'],['1.7','17']]) {
  const header=Buffer.from(`%PDF-${version}\n%\xe2\xe3\xcf\xd3\n`,'latin1');
  const objects=[header];
  const offsets=[];
  let length=header.length;
  for (const [index,value] of table.entries()){
    offsets.push(length);
    const supported=version==='1.7' && index===8 ? image([17,141,84],24,24)
      : version==='1.7' && index===15 ? value.replace(' /OC 15 0 R /DefaultForPrinting',' /DefaultForPrinting') : value;
    const object=Buffer.concat([ascii(`${index+1} 0 obj\n`),typeof supported==='string'?ascii(supported):supported,ascii('\nendobj\n')]);
    objects.push(object);
    length+=object.length;
  }
  const body=Buffer.concat(objects);
  const id=createHash('sha256').update(body).digest('hex').slice(0,32);
  const rows=offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n \n').join('');
  const xref=ascii(`xref\n0 ${offsets.length+1}\n0000000000 65535 f \n${rows}trailer\n<< /Size ${offsets.length+1} /Root 1 0 R /ID [<${id}> <${id}>] >>\nstartxref\n${length}\n%%EOF\n`);
  writeFileSync(join(target,`pdf${suffix}-alternate-image-selection.pdf`),Buffer.concat([body,xref]));
}
