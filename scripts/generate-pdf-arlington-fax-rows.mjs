import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-fax-rows');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const writer=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(writer).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const hash=data=>createHash('sha256').update(data).digest('hex');
const width=32,height=8;
const background=[85,107,134];
const rowCodes={
    A:'10011'+'000101'+'101010', // white 8, black 8, white 16
    B:'101010'+'000101'+'10011', // white 16, black 8, white 8
    W:'00011011',
    X:'00000000111', // invalid white Huffman word without an EOL inside it
};
const packed={
    A:[255,0,255,255],
    B:[255,255,0,255],
    W:[255,255,255,255],
};
const chart=['A','B','A','W','B','A','W','B'];
const damaged=['A','X','X','W','B','A','W','B'];
const recovered=['A','A','W','W','B','A','W','B'];
const eol='000000000001';
const toBytes=bits=>Buffer.from(bits.padEnd(Math.ceil(bits.length/8)*8,'0').match(/.{8}/gu).map(octet=>parseInt(octet,2)));
const group3=rows=>toBytes(rows.map(row=>eol+rowCodes[row]).join('')+eol.repeat(6));
const rle=rows=>Buffer.concat(rows.map(row=>toBytes(rowCodes[row])));

const cases=[
    {name:'Framed',label:'EOL and RTC override Rows',expected:chart,encoded:group3(chart),tiffCompression:3,
        parms:{K:0,Columns:width,Rows:2,EndOfLine:true,EndOfBlock:true}},
    {name:'Aligned',label:'Aligned, row-count stop',expected:chart,encoded:rle(chart),tiffCompression:2,
        parms:{K:0,Columns:width,Rows:height,EncodedByteAlign:true,EndOfBlock:false}},
    {name:'Recovered',label:'Two damaged rows',expected:recovered,encoded:group3(damaged),tiffCompression:3,
        parms:{K:0,Columns:width,Rows:height,EndOfLine:true,EndOfBlock:true,DamagedRowsBeforeError:2}},
];

const objects=[];
const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const stream=(data,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const catalog=add(null),pages=add(null),page=add(null);
const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),FontBBox:[-23,-250,715,805],
    Flags:33,ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
    FontDescriptor:descriptor,FirstChar:32,LastChar:126,Widths:Array(95).fill(600)}));
const xObjects={};
const mediaBox=[0,0,432,157];
let paint='1 g 0 0 432 157 re f .08 .18 .29 rg BT /F 16 Tf 17 131 Td (Fax scan-line calibration) Tj ET\n';
const swatches=cases.map(({name:alias,label,expected,encoded,parms,tiffCompression},index)=>{
    const x=12+144*index,y=28;
    const heightInPage=88,widthInPage=128;
    const rgb=background.map(value=>value/255).join(' ');
    xObjects[alias]=stream(encoded,{Type:name('XObject'),Subtype:name('Image'),Width:width,Height:height,
        Filter:name('CCITTFaxDecode'),ColorSpace:name('DeviceGray'),BitsPerComponent:1,DecodeParms:dict(parms)});
    paint+=`${rgb} rg ${x} ${y} ${widthInPage} ${heightInPage} re f\nq ${widthInPage} 0 0 ${heightInPage} ${x} ${y} cm /${alias} Do Q\n`+
        `.08 .18 .29 rg BT /F 8 Tf ${x} 13 Td (${label}) Tj ET\n`;
    const raw=Buffer.from(expected.flatMap(row=>packed[row]));
    return {name:alias,parms,x,y,widthInPage,heightInPage,tiffCompression,expectedSha256:hash(raw),rows:raw.toString('hex'),
        streamSha256:hash(encoded),...(alias==='Recovered'?{repairedStream:group3(recovered).toString('hex')}: {})};
});
set(catalog,dict({Type:name('Catalog'),Pages:pages}));
set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
set(page,dict({Type:name('Page'),Parent:pages,MediaBox:mediaBox,Contents:stream(paint),
    Resources:dict({Font:dict({F:font}),XObject:dict(xObjects)})}));
const title='Fax scan-line calibration';
const info=add(dict({Title:title,Creator:'mokrew test1'}));
const id={kind:'hex-bytes',data:Buffer.from(hash(title).slice(0,32),'hex')};
const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[id,id]},'2.0');
const filename='pdf20-fax-scan-line-calibration.pdf';
mkdirSync(output,{recursive:true});
writeFileSync(join(output,filename),bytes);
writeFileSync(join(output,'manifest.json'),JSON.stringify({filename,version:'2.0',sha256:hash(bytes),
    source:'ISO 32000-2 §7.4.6 Table 11 and ITU-T Recommendation T.4',width,height,background,swatches},null,2)+'\n');
