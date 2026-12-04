import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';

const folder=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-collection-folder-presentation');
mkdirSync(folder,{recursive:true});
const ascii=text=>Buffer.from(text,'ascii');
const stream=(body,entries='')=>{
  const data=typeof body==='string'?ascii(body):body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`),data,ascii('\nendstream')]);
};
const width=32;
const height=16;
const pixels=Buffer.alloc(width*height*3);
for(let y=0;y<height;y++) for(let x=0;x<width;x++){
  pixels.set(x<width/2 ? [12,110,95] : [205,146,47],(y*width+x)*3);
}
const objects=[
  '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles 5 0 R >> /Collection 8 0 R >>',
  '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 224 128] /Resources << >> /Contents 4 0 R >>',
  stream('0.05 0.43 0.37 rg 20 24 96 80 re f\n0.80 0.57 0.18 rg 116 24 80 38 re f\n'),
  '<< /Names [(<1>soundings.csv) 6 0 R] >>',
  '<< /Type /Filespec /F (soundings.csv) /UF (soundings.csv) /EF << /F 7 0 R /UF 7 0 R >> /Thumb 15 0 R >>',
  stream('channel,depth\n1,7\n','/Type /EmbeddedFile /Subtype /text#2Fcsv /Params << /Size 18 >>'),
  '<< /Type /Collection /View /C /Navigator 9 0 R /Folders 10 0 R /Schema 14 0 R /D (<1>soundings.csv) >>',
  '<< /Type /Navigator /Layout /Tree >>',
  '<< /Type /Folder /ID 0 /Name (Harbor survey) /Child 11 0 R /Free [3 2147483647] >>',
  '<< /Type /Folder /ID 1 /Name (Near channel) /Parent 10 0 R /Next 12 0 R /CI 13 0 R /Thumb 15 0 R >>',
  '<< /Type /Folder /ID 2 /Name (Far channel) /Parent 10 0 R /CI << /Type /CollectionItem /Team (Crew two) /Reading 12 /Private (ignored) >> /Thumb 15 0 R >>',
  '<< /Type /CollectionItem /Team (Crew one) /Reading 7 /Private (ignored) >>',
  '<< /Type /CollectionSchema /Team << /Type /CollectionField /Subtype /S /N (Survey team) /O 0 /E true >> /Reading << /Type /CollectionField /Subtype /N /N (Readings) /O 1 /E true >> /Private << /Type /CollectionField /Subtype /S /N (Private) /O 2 /V false /E true >> >>',
  stream(deflateSync(pixels),`/Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode`),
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
writeFileSync(join(folder,'pdf20-collection-folder-presentation.pdf'),Buffer.concat([body,xref]));
