import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {deflateSync} from 'node:zlib';

const folder=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-associated-file-presentation');
mkdirSync(folder,{recursive:true});
const ascii=text=>Buffer.from(text,'ascii');
const stream=(body,entries='')=>{
  const data=typeof body==='string'?ascii(body):body;
  return Buffer.concat([ascii(`<< ${entries} /Length ${data.length} >>\nstream\n`),data,ascii('\nendstream')]);
};
const file=(name,embedded)=>`<< /Type /Filespec /F (${name}) /UF (${name}) /AFRelationship /Data
  /EF << /F ${embedded} 0 R /UF ${embedded} 0 R >> /CI 9 0 R /Thumb 10 0 R >>`;
const data=value=>stream(value,`/Type /EmbeddedFile /Subtype /text#2Fcsv /Params << /Size ${Buffer.byteLength(value)} /ModDate (D:20251006090000Z) >>`);
const field=(kind,label,order,editable=true,visible=true)=>`<< /Type /CollectionField /Subtype /${kind} /N (${label})
  /O ${order} /E ${editable} /V ${visible} >>`;

const width=40,height=24;
const pixels=Buffer.alloc(width*height*3);
for(let y=0;y<height;y++) for(let x=0;x<width;x++){
  const color=x<width/2 ? [33,71,121] : y<height/2 ? [238,165,61] : [231,242,251];
  pixels.set(color,(y*width+x)*3);
}
const objects=[
  '<< /Type /Catalog /Pages 2 0 R /AF [5 0 R 6 0 R] /Names << /EmbeddedFiles 11 0 R >> /Collection 12 0 R >>',
  '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 140] /Resources << >> /Contents 4 0 R >>',
  stream('0.13 0.28 0.47 rg 20 24 96 92 re f\n0.93 0.65 0.24 rg 116 24 104 46 re f\n'),
  file('berth-a.csv',7),
  file('berth-b.csv',8),
  data('station,reading\nA,6\n'),
  data('station,reading\nB,9\n'),
  '<< /Type /CollectionItem /Station (South berth) /Priority 6 /Inspected (D:20251006) /Serial (Station 17) /Lot << /Type /CollectionSubitem /D (4) /P (B-) >> /Internal (draft) >>',
  stream(deflateSync(pixels),`/Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode`),
  '<< /Names [(berth-a.csv) 5 0 R (berth-b.csv) 6 0 R] >>',
  '<< /Type /Collection /Schema 13 0 R /D (berth-a.csv) /View /D >>',
  `<< /Type /CollectionSchema /Station ${field('S','Station',0)} /Priority ${field('N','Priority',1)}
    /Inspected ${field('D','Inspected',2)} /Serial ${field('S','Serial number',3,false)} /Lot ${field('S','Lot',4)}
    /Internal ${field('S','Internal',5,true,false)} >>`,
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
writeFileSync(join(folder,'pdf20-associated-file-presentation.pdf'),Buffer.concat([body,xref]));
